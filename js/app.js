/* AI專案提案導引 — 主程式 (版次: 2026/07 橫式 PPTX 模版標準)
 * 1. 產出格式：全橫式 16:9 原生 PowerPoint (.pptx)，支援 As-Is / To-Be 向量形狀編輯
 * 2. 移除所有 PMO 角色欄位，僅保留 PM 與 TPM
 * 3. 支援「提案單位」與「實際使用單位／驗測窗口」分流設定
 * 4. 專案命名規範輔助（10 字公式、字數即時提醒、快捷 Chips、8 大範例折疊對照）
 * 5. 一般提案與 OCR 快速通關皆完整支援「多使用者角色」與「FTE 量化效益自動試算」
 * 6. 全面移除各頁「依據：簡報出處」標籤
 * 7. 頁面右上角常駐 [P數字-數字] 頁面代號徽章
 */
(function () {
  'use strict';

  const F = window.FLOW;
  const N = F.nodes;
  const STORE_KEY = 'aiGuide.v202611.v30';

  /* 原生按需載入器（file:// 與內網 HTTP 皆 100% 相容，免建置） */
  const _loadedScripts = new Map();
  const _appSrcAttr = (document.querySelector('script[src*="js/app.js"]')?.getAttribute('src') || '');
  const _assetVerMatch = _appSrcAttr.match(/\?v=([0-9a-zA-Z_-]+)/);
  const _assetVerQ = _assetVerMatch ? `?v=${_assetVerMatch[1]}` : '';
  function loadScriptOnce(src, withVer = true) {
    if (_loadedScripts.has(src)) return _loadedScripts.get(src);
    const p = new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = (withVer && _assetVerQ && !src.includes('?')) ? `${src}${_assetVerQ}` : src;
      s.onload = () => resolve(true);
      s.onerror = () => {
        _loadedScripts.delete(src);
        reject(new Error(`無法載入元件：${src}`));
      };
      document.head.appendChild(s);
    });
    _loadedScripts.set(src, p);
    return p;
  }
  window.FAPGT_LOAD_SCRIPT = loadScriptOnce;
  const v3ChipsHtml = (attrs, chips) => `<div class="v3-chip-bar" role="group" aria-label="快捷帶入範例">${chips.map(c => `<button type="button" class="v3-chip" data-act="v3-chip" ${attrs} data-chip-text="${esc(c)}">＋ ${esc(c)}</button>`).join('')}</div>`;
  const $ = (s, el = document) => el.querySelector(s);
  const $$ = (s, el = document) => Array.from(el.querySelectorAll(s));
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const nl2br = (s) => esc(s).replace(/\n/g, '<br>');
  const xmlEscape = (s) => String(s == null ? '' : s)
    .replace(/\u000B/g, '\n')
    .replace(/[\x00-\x08\x0C\x0E-\x1F\x7F]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');
  const fmtN = (n, d = 2) => {
    const num = Number(n);
    return Number.isFinite(num) ? num.toLocaleString('zh-TW', { maximumFractionDigits: d, minimumFractionDigits: 0 }) : '0';
  };

  /* ================= 狀態定義 ================= */
  function blankUser() {
    return { unit: '', role: '', count: '', task: '', freq: '每日', minutes: '', times: '' };
  }
  function blankUseUnit() {
    return { division: '', dept: '', testerName: '' };
  }
  function blankBenefit() {
    return {
      calcMode: 'per_person',
      totalPeriod: 'month',
      overallPeriod: 'month',
      task: '',
      peopleCount: '',
      frequencyCount: '',
      frequencyUnit: '',
      totalVolume: '',
      currentMinutes: '',
      futureMinutes: '',
      currentHours: '',
      futureHours: '',
      savingPct: '',
      legacyMonthlyVolume: ''
    };
  }
  function blankOcrField() {
    return { name: '', hasPii: '', maskedContent: '', exampleAnswer: '', notes: '' };
  }
  function normalizeOcrField(f) {
    const nf = Object.assign(blankOcrField(), f || {});
    if (nf.hasPii === '不確定') nf.hasPii = '';
    if (nf.hasPii === '否' || nf.hasPii === '無個資') nf.hasPii = '無';
    if (nf.hasPii === '有個資' || nf.hasPii === '有個資 (需遮蔽)' || nf.hasPii === '有個資(需遮蔽)') nf.hasPii = '有';
    if (nf.hasPii === '有個資 (不需遮蔽)' || nf.hasPii === '有個資(不需遮蔽)') nf.hasPii = '有_不需遮蔽';
    if (nf.hasPii !== '有') nf.maskedContent = '';
    return nf;
  }
  function syncDocLegacySystems(doc) {
    if (!doc) return doc;
    const srcParts = [doc.sourceA, doc.storageB2].map(v => String(v || '').trim()).filter(Boolean);
    if (srcParts.length) doc.inputSystem = Array.from(new Set(srcParts)).join(' → ');
    if (String(doc.storageD || '').trim()) doc.outputSystem = String(doc.storageD || '').trim();
    return doc;
  }
  function blankDoc() {
    return {
      name: '',
      sourceA: '',
      noBranchB1: true,
      transferAB1: '無',
      storageB1: '無',
      transferAB2: '',
      storageB2: '',
      entrySystem: '',
      hasTempStorage: false,
      tempStorage: '',
      transferB2C: '',
      transferCD: '',
      storageD: '',
      inputSystem: '',
      outputSystem: '',
      isOcr: '',
      volume: '',
      printed: '',
      clear: '',
      complexity: '',
      avgPages: '',
      unitCostPerPage: '',
      expectedSeconds: '',
      targetFields: [blankOcrField()],
      layoutImages: []
    };
  }
  function normalizeDoc(doc) {
    const normalized = Object.assign(blankDoc(), doc);
    normalized.expectedSeconds = normalized.expectedSeconds == null ? '' : String(normalized.expectedSeconds).trim();
    if (!String(normalized.sourceA || '').trim() && String(normalized.inputSystem || '').trim()) {
      normalized.sourceA = String(normalized.inputSystem).trim();
    }
    if (!String(normalized.storageD || '').trim() && String(normalized.outputSystem || '').trim()) {
      normalized.storageD = String(normalized.outputSystem).trim();
    }
    if (doc && typeof doc.noBranchB1 === 'boolean') {
      normalized.noBranchB1 = doc.noBranchB1;
    } else {
      const hasB1Data = (String(doc?.transferAB1 || '').trim() && String(doc?.transferAB1 || '').trim() !== '無')
        || (String(doc?.storageB1 || '').trim() && String(doc?.storageB1 || '').trim() !== '無');
      normalized.noBranchB1 = !hasB1Data;
    }
    if (normalized.noBranchB1) {
      normalized.transferAB1 = '無';
      normalized.storageB1 = '無';
    }
    if (normalized.printed === '不確定') normalized.printed = '';
    if (normalized.clear === '不確定') normalized.clear = '';
    if (normalized.complexity === '不確定') normalized.complexity = '';
    syncDocLegacySystems(normalized);
    if (!Array.isArray(normalized.targetFields) || !normalized.targetFields.length) {
      normalized.targetFields = [blankOcrField()];
    } else {
      normalized.targetFields = normalized.targetFields.map(normalizeOcrField);
    }
    if (!Array.isArray(normalized.layoutImages)) {
      normalized.layoutImages = [];
    }
    return normalized;
  }
  function blankExpansionField(change = '保留') { return { name: '', change, newName: '' }; }
  function blankExpansionDoc() {
    return { name: '', fields: '', expectedSeconds: '', fieldItems: [blankExpansionField()], targetFields: [blankOcrField()], layoutImages: [] };
  }
  function normalizeExpansionDoc(doc) {
    const normalized = Object.assign(blankExpansionDoc(), doc);
    normalized.expectedSeconds = normalized.expectedSeconds == null ? '' : String(normalized.expectedSeconds).trim();
    if (Array.isArray(doc.fieldItems) && doc.fieldItems.length) {
      normalized.fieldItems = doc.fieldItems.map(item => Object.assign(blankExpansionField(), item));
    } else {
      const names = String(doc.fields || '').split(/[、,，;；\n]+/).map(name => name.trim()).filter(Boolean);
      normalized.fieldItems = names.length ? names.map(name => Object.assign(blankExpansionField(), { name })) : [blankExpansionField()];
    }
    if (Array.isArray(doc.targetFields) && doc.targetFields.length) {
      normalized.targetFields = doc.targetFields.map(normalizeOcrField);
    } else {
      const valid = (normalized.fieldItems || []).filter(f => f.name && f.name.trim() && f.change !== '刪除');
      if (valid.length) {
        normalized.targetFields = valid.map(f => normalizeOcrField({
          name: f.change === '修改' && f.newName ? f.newName : f.name,
          notes: f.change ? `(${f.change})` : ''
        }));
      } else {
        normalized.targetFields = [blankOcrField()];
      }
    }
    if (!Array.isArray(normalized.layoutImages)) {
      normalized.layoutImages = [];
    }
    return normalized;
  }
  function normalizeNewExpansionDoc(doc) {
    const normalized = normalizeDoc(doc || {});
    const hasTarget = Array.isArray(doc?.targetFields) && doc.targetFields.some(f => String(f?.name || '').trim());
    if (!hasTarget && Array.isArray(doc?.fieldItems)) {
      const valid = doc.fieldItems.filter(f => String(f?.name || '').trim() && f.change !== '刪除');
      if (valid.length) {
        normalized.targetFields = valid.map(f => normalizeOcrField({
          name: f.change === '修改' && f.newName ? f.newName : f.name,
          notes: f.change && f.change !== '保留' ? `(${f.change})` : ''
        }));
      }
    }
    return normalized;
  }
  function formatScenarioKey(val) {
    if (Array.isArray(val)) return val.map(x => String(x || '').trim()).filter(Boolean).slice().sort().join(',');
    return String(val || '').trim();
  }
  const OCR_SYS_KEYS = ['sourceA', 'noBranchB1', 'transferAB1', 'storageB1', 'transferAB2', 'storageB2', 'entrySystem', 'hasTempStorage', 'tempStorage', 'transferB2C', 'transferCD', 'storageD'];
  function blankOcrFlowGroup(docIndices = []) {
    return {
      id: newId(),
      docIndices: Array.isArray(docIndices) ? docIndices.slice() : [],
      sourceA: '',
      noBranchB1: true,
      transferAB1: '無',
      storageB1: '無',
      transferAB2: '',
      storageB2: '',
      entrySystem: '',
      hasTempStorage: false,
      tempStorage: '',
      transferB2C: '',
      transferCD: '',
      storageD: ''
    };
  }
  function ocrDocPassRaw(doc) {
    return Boolean(doc && doc.isOcr === '是' && (doc.printed === '是' || doc.printed === '少量手寫') && doc.clear === '是');
  }
  function ocrSysSignature(obj) {
    return OCR_SYS_KEYS.map(k => String(obj?.[k] ?? '').trim()).join('||');
  }
  function hasAnyOcrSysFilled(obj) {
    return Boolean(obj && ['sourceA', 'transferAB2', 'storageB2', 'transferB2C', 'transferCD', 'storageD'].some(k => String(obj[k] || '').trim()));
  }
  function ensureOcrFlowGroups(ocrObj) {
    if (!ocrObj) return;
    const docs = Array.isArray(ocrObj.docs) ? ocrObj.docs : [];
    const qIndices = [];
    docs.forEach((d, idx) => { if (ocrDocPassRaw(d)) qIndices.push(idx); });
    if (ocrObj.sameFlowForAll === undefined) ocrObj.sameFlowForAll = true;
    const hasValidGroups = Array.isArray(ocrObj.flowGroups) && ocrObj.flowGroups.length > 0;
    const groupsHaveData = hasValidGroups && ocrObj.flowGroups.some(hasAnyOcrSysFilled);

    if (!hasValidGroups || (!groupsHaveData && qIndices.some(di => hasAnyOcrSysFilled(docs[di])))) {
      // 從既有文件重建分組（相容舊草稿與 Excel 批次匯入）
      const sigMap = new Map();
      qIndices.forEach(di => {
        const d = docs[di];
        const sig = ocrSysSignature(d);
        if (!sigMap.has(sig)) {
          const g = blankOcrFlowGroup([di]);
          OCR_SYS_KEYS.forEach(k => { g[k] = d[k]; });
          sigMap.set(sig, g);
        } else {
          sigMap.get(sig).docIndices.push(di);
        }
      });
      const built = Array.from(sigMap.values());
      if (built.length > 1) {
        ocrObj.sameFlowForAll = false;
        ocrObj.flowGroups = built;
      } else if (built.length === 1) {
        ocrObj.sameFlowForAll = true;
        ocrObj.flowGroups = built;
      } else {
        ocrObj.flowGroups = [blankOcrFlowGroup(qIndices)];
      }
      return;
    }

    // 清理無效索引，並為尚未歸屬的新技術符合文件補到第 1 組（僅於同流程模式）
    ocrObj.flowGroups.forEach(g => {
      g.docIndices = Array.isArray(g.docIndices)
        ? g.docIndices.filter(di => qIndices.includes(di))
        : [];
    });
    if (ocrObj.sameFlowForAll !== false) {
      ocrObj.flowGroups[0].docIndices = qIndices.slice();
    } else if (qIndices.length > 0) {
      const covered = new Set();
      ocrObj.flowGroups.forEach(g => g.docIndices.forEach(di => covered.add(di)));
      if (covered.size === 0) {
        ocrObj.flowGroups[0].docIndices = qIndices.slice();
      }
    }
  }
  function syncFlowGroupsToDocs() {
    if (!S?.ocr) return;
    ensureOcrFlowGroups(S.ocr);
    const docs = S.ocr.docs || [];
    const groups = S.ocr.flowGroups || [];
    if (!groups.length) return;
    if (S.ocr.sameFlowForAll !== false) {
      const g = groups[0];
      docs.forEach(d => {
        if (!ocrDocPassRaw(d)) return;
        OCR_SYS_KEYS.forEach(k => { d[k] = g[k]; });
        syncDocLegacySystems(d);
      });
    } else {
      groups.forEach(g => {
        (g.docIndices || []).forEach(di => {
          const d = docs[di];
          if (!d || !ocrDocPassRaw(d)) return;
          OCR_SYS_KEYS.forEach(k => { d[k] = g[k]; });
          syncDocLegacySystems(d);
        });
      });
    }
  }
  function normalizeOcrState(rawOcr, rawForm, rawBenefits) {
    const base = blankState().ocr;
    const ocr = Object.assign({}, base, rawOcr || {});
    if (!['self', 'cross_unit'].includes(ocr.expansionMode)) ocr.expansionMode = 'self';
    if (!['pending', 'amount'].includes(ocr.apiCostStatus)) ocr.apiCostStatus = 'pending';
    if (!rawOcr || rawOcr.ocrAnnualFteCost === undefined) {
      ocr.ocrAnnualFteCost = String(rawForm?.annualFteCost || '').trim() || '1000000';
    }
    ocr.docs = Array.isArray(ocr.docs) && ocr.docs.length
      ? ocr.docs.map(normalizeDoc)
      : [blankDoc()];
    const legacyPrevious = String(ocr.previousDocs || '').trim();
    const legacyNew = String(ocr.newDocs || '').trim();
    ocr.previousDocuments = Array.isArray(ocr.previousDocuments) && ocr.previousDocuments.length
      ? ocr.previousDocuments.map(normalizeExpansionDoc)
      : [normalizeExpansionDoc({ name: legacyPrevious })];
    ocr.newDocuments = Array.isArray(ocr.newDocuments)
      ? ocr.newDocuments.map(normalizeNewExpansionDoc).filter(doc =>
          String(doc.name || '').trim() || doc.isOcr || doc.volume || doc.printed || doc.clear || doc.complexity ||
          (doc.targetFields || []).some(f => String(f.name || '').trim()) ||
          (doc.layoutImages && doc.layoutImages.length))
      : (legacyNew ? [normalizeNewExpansionDoc({ name: legacyNew })] : []);
    if (!ocr.hasNewFte && ocr.isExpansion === '是' &&
        Array.isArray(rawBenefits) && rawBenefits.some(row => Object.values(row || {}).some(v => String(v == null ? '' : v).trim()))) {
      ocr.hasNewFte = '是';
    }
    ensureOcrFlowGroups(ocr);
    return ocr;
  }
  function blankKmDocument() {
    return { name: '', source: '', location: '', count: '', owner: '', audience: '', frequency: '' };
  }
  function blankSituation() {
    return { situation: '', frequency: '' };
  }
  function blankSystem() {
    return { name: '', status: '', devType: '', vendor: '', devCost: '' };
  }
  function blankPiiItem() {
    return { type: '', detail: '' };
  }
  function blankDataSource() {
    return { name: '', format: '', location: '', quantity: '' };
  }
  function blankWorkflowStep(stage = 'both') {
    const normStage = (stage === 'tobe_only' || stage === 'asis_only') ? stage : 'both';
    return {
      id: newId(),
      name: '',
      stage: normStage,
      roles: [],
      roleCustom: '',
      action: '',
      pain: '',
      frequency: '',
      system: '',
      isAiAssisted: normStage === 'tobe_only',
      aiHelp: '',
      asIsReview: '',
      manualWork: ''
    };
  }
  const ATTACHMENT_DB = 'aiGuide.attachments.v1';
  const IMAGE_LIMIT = 5 * 1024 * 1024;
  const TOTAL_IMAGE_LIMIT = 20 * 1024 * 1024;
  function newId() { return crypto.randomUUID ? crypto.randomUUID() : `${Date.now()}-${Math.random().toString(36).slice(2)}`; }
  function imageDb() {
    return new Promise((resolve, reject) => {
      if (!window.indexedDB) return reject(new Error('此瀏覽器不支援本機圖片儲存'));
      const request = indexedDB.open(ATTACHMENT_DB, 1);
      request.onupgradeneeded = () => request.result.createObjectStore('images');
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
  }
  async function imageStore(mode, operation) {
    const db = await imageDb();
    try {
      return await new Promise((resolve, reject) => {
        const request = operation(db.transaction('images', mode).objectStore('images'));
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
    } finally { db.close(); }
  }
  const putImage = (id, blob) => imageStore('readwrite', store => store.put(blob, id));
  const getImage = id => imageStore('readonly', store => store.get(id));
  const removeImage = id => imageStore('readwrite', store => store.delete(id));
  const clearImages = () => imageStore('readwrite', store => store.clear());
  function normalizeAttachments(state, data) {
    state.attachments = Array.isArray(data.attachments) ? data.attachments.map(item => ({
      id: String(item.id || newId()), title: String(item.title || ''),
      images: Array.isArray(item.images) ? item.images.map(img => ({
        id: String(img.id || ''), name: String(img.name || ''), type: String(img.type || ''),
        size: Number(img.size || 0), width: Number(img.width || 0), height: Number(img.height || 0)
      })).filter(img => img.id) : []
    })) : [];
  }

  function blankMentor() {
    return {
      stage1Goal: '',
      stage2Materials: '',
      stage3Training: '',
      stage4Review: '',
      courseTopic: '',
      courseCount: '',
      materialTypes: [],
      materialOther: '',
      trainFreqYearly: '',
      trainPeoplePerPeriod: '',
      trainTimesPerPerson: '',
      trainAvgMinutes: ''
    };
  }

  const blankState = () => ({
    v: 12,
    history: [],
    form: {
      projectName: '',
      division: '',
      dept: '',
      section: '',
      name: '',
      ext: '',
      email: '',
      useSameUnit: '', // '', 'yes', 'all', 'no'
      useUnits: [blankUseUnit()],
      useDivision: '',
      useDept: '',
      useSection: '',
      useTesterName: '',
      useTesterExt: '',
      useTesterEmail: '',
      allBankStaff: false,
      hasSys: '',
      sysDetail: '',
      hasPII: '',
      piiDetail: '',
      hasBudget: '',
      budgetInfo: '',
      annualFteCost: '',
      actualMonthlyCases: '',
      kmOtherSource: '',
      kmInterface: '',
      kmPlatformOther: '',
      flow: '',
      pain: '',
      aiPoint: '',
      benefit: ''
    },
    users: [blankUser()],
    benefits: [blankBenefit()],
    dataSources: [blankDataSource()],
    attachments: [],
    systems: [blankSystem()],
    piiItems: [blankPiiItem()],
    choices: {},
    ocr: {
      isExpansion: '',
      expansionMode: 'self', // 'self' (本單位擴充) | 'cross_unit' (跨單位共用擴充)
      sourceOwnerUnit: '',   // 跨單位共用時之原上線單位
      previousCaseNo: '',
      previousFte: '',
      hasNewFte: '',
      apiCostStatus: 'pending', // 'pending' (待評估) | 'amount' (預估金額)
      apiCostAmount: '',
      ocrAnnualFteCost: '1000000',
      previousDocuments: [blankExpansionDoc()],
      newDocuments: [],
      docs: [blankDoc()],
      sameFlowForAll: true,
      flowGroups: [blankOcrFlowGroup()],
      sampleAck: false
    },
    kmPrivateDetails: [],
    kmDocuments: [blankKmDocument()],
    situations: [blankSituation()],
    workflowEntryBranch: null,
    workflowSteps: [blankWorkflowStep()],
    mentor: blankMentor(),
    _activeScenarioKey: '',
    createdAt: new Date().toISOString(),
    updatedAt: null
  });

  let S = load();
  const openDetailsSet = new Set();
  const previewUrls = new Set();
  function clearPreviewUrls() {
    previewUrls.forEach(url => URL.revokeObjectURL(url));
    previewUrls.clear();
  }
  async function hydrateAttachmentPreviews() {
    for (const el of $$('[data-preview-image]', $('#view'))) {
      try {
        const blob = await getImage(el.dataset.previewImage);
        if (!blob || !el.isConnected) continue;
        const url = URL.createObjectURL(blob);
        previewUrls.add(url);
        el.src = url;
      } catch (err) { console.warn('無法讀取附件預覽', err); }
    }
  }
  function imageDimensions(file) {
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(file);
      const img = new Image();
      img.onload = () => { URL.revokeObjectURL(url); resolve({ width: img.naturalWidth, height: img.naturalHeight }); };
      img.onerror = () => { URL.revokeObjectURL(url); reject(new Error('無法讀取圖片，請改用 PNG 或 JPG')); };
      img.src = url;
    });
  }
  function blobDataUrl(blob) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(reader.error);
      reader.readAsDataURL(blob);
    });
  }
  async function addAttachmentImages(itemId, files) {
    const item = S.attachments.find(entry => entry.id === itemId);
    if (!item || !files.length) return;
    const existingSize = S.attachments.flatMap(entry => entry.images).reduce((sum, img) => sum + img.size, 0);
    const addedSize = files.reduce((sum, file) => sum + file.size, 0);
    if (files.some(file => !['image/png', 'image/jpeg'].includes(file.type))) return toast('附件只接受 PNG 或 JPG 圖片');
    if (files.some(file => file.size > IMAGE_LIMIT)) return toast('每張圖片不可超過 5 MB');
    if (existingSize + addedSize > TOTAL_IMAGE_LIMIT) return toast('附件圖片合計不可超過 20 MB');
    const prepared = [];
    try {
      for (const file of files) {
        const dimensions = await imageDimensions(file);
        prepared.push({ id: newId(), name: file.name, type: file.type, size: file.size, ...dimensions, blob: file });
      }
      for (const img of prepared) await putImage(img.id, img.blob);
      item.images.push(...prepared.map(({ blob, ...meta }) => meta));
      save(); render();
      toast(`已加入 ${prepared.length} 張附件圖片`);
    } catch (err) {
      await Promise.all(prepared.map(img => removeImage(img.id).catch(() => {})));
      toast(err.message || '圖片儲存失敗，請重試');
    }
  }
  async function addOcrLayoutImage(docIdx, file, kind = 'doc') {
    if (!file) return;
    const doc = kind === 'doc' ? S.ocr.docs[docIdx] : (kind === 'expNew' ? S.ocr.newDocuments[docIdx] : S.ocr.previousDocuments[docIdx]);
    if (!doc) return;
    if (!['image/png', 'image/jpeg'].includes(file.type)) return toast('示意圖只接受 PNG 或 JPG 圖片');
    if (file.size > IMAGE_LIMIT) return toast('每張圖片不可超過 5 MB');
    try {
      const dimensions = await imageDimensions(file);
      const imgData = { id: newId(), name: file.name, type: file.type, size: file.size, ...dimensions };
      await putImage(imgData.id, file);
      if (!Array.isArray(doc.layoutImages)) doc.layoutImages = [];
      doc.layoutImages.push(imgData);
      save();
      render();
      toast(`已成功加入「${doc.name || `第 ${docIdx + 1} 項文件`}」位置示意圖！`);
    } catch (err) {
      toast(err.message || '圖片儲存失敗，請重試');
    }
  }
  async function deleteOcrLayoutImage(docIdx, imgIdx, kind = 'doc') {
    const doc = kind === 'doc' ? S.ocr.docs[docIdx] : (kind === 'expNew' ? S.ocr.newDocuments[docIdx] : S.ocr.previousDocuments[docIdx]);
    if (!doc || !doc.layoutImages || !doc.layoutImages[imgIdx]) return;
    const img = doc.layoutImages[imgIdx];
    doc.layoutImages.splice(imgIdx, 1);
    await removeImage(img.id).catch(() => {});
    save();
    render();
    toast('已移除示意圖');
  }
  function stateFromObject(obj) {
    if (!obj || typeof obj !== 'object') return blankState();
    const res = Object.assign(blankState(), obj);
    res.form = Object.assign(blankState().form, obj.form || {});
    res.form.allBankStaff = Boolean(res.form.allBankStaff);
    if (!Array.isArray(res.form.useUnits) || !res.form.useUnits.length) {
      if (res.form.useDivision || res.form.useDept || res.form.useTesterName) {
        res.form.useUnits = [{ division: res.form.useDivision || '', dept: res.form.useDept || '', testerName: res.form.useTesterName || '' }];
      } else {
        res.form.useUnits = [blankUseUnit()];
      }
    }
    if (res.form.kmInterface === '行內 KM2.0 知識檢索平台') res.form.kmInterface = '行內知識檢索引擎';
    res.users = Array.isArray(res.users) && res.users.length
      ? res.users.map(user => Object.assign(blankUser(), user)) : [blankUser()];
    res.benefits = normalizeBenefits(obj);
    res.ocr = normalizeOcrState(obj.ocr, res.form, res.benefits);
    normalizeDataSources(res, obj);
    normalizeResourceRows(res, obj);
    normalizeKmDocuments(res, obj);
    normalizeSituations(res, obj);
    res.mentor = Object.assign(blankMentor(), (obj.mentor && typeof obj.mentor === 'object') ? obj.mentor : {});
    res.mentor.materialTypes = Array.isArray(res.mentor.materialTypes) ? res.mentor.materialTypes.map(x => String(x || '')) : [];
    if (!res.createdAt) res.createdAt = res.updatedAt || new Date().toISOString();
    res.scenarioDrafts = (obj.scenarioDrafts && typeof obj.scenarioDrafts === 'object') ? obj.scenarioDrafts : {};
    res._activeScenarioKey = obj._activeScenarioKey || formatScenarioKey(res.choices?.scenario);
    normalizeWorkflowSteps(res, obj);
    syncWorkflowToState(res);
    normalizeAttachments(res, obj);
    res.history = Array.isArray(res.history) ? res.history.filter(h => N[h]) : [];
    return res;
  }

  function load() {
    try {
      const raw = localStorage.getItem(STORE_KEY);
      if (raw) return stateFromObject(JSON.parse(raw));
    } catch (e) { /* ignore */ }
    return blankState();
  }

  function normalizeBenefits(data) {
    if (Array.isArray(data.benefits) && data.benefits.length) {
      return data.benefits.map(b => {
        const row = Object.assign(blankBenefit(), b);
        if (b.monthlyPerPerson && !b.frequencyCount) {
          row.frequencyCount = String(b.monthlyPerPerson);
          row.frequencyUnit = 'month';
        }
        if (b.monthlyVolume && !b.peopleCount && !row.frequencyCount && !b.legacyMonthlyVolume) {
          row.legacyMonthlyVolume = String(b.monthlyVolume);
        }
        delete row.monthlyVolume;
        delete row.monthlyPerPerson;
        return row;
      });
    }
    // 舊版使用者表的次數是每人每月次數；不猜測缺少的人數或導入後耗時。
    const legacy = (Array.isArray(data.users) ? data.users : []).filter(u => Number(u.minutes) > 0 && Number(u.times) > 0)
      .map(u => ({
        task: String(u.task || u.role || ''),
        peopleCount: String(u.count || ''),
        frequencyCount: String(u.times),
        frequencyUnit: 'month',
        currentMinutes: String(u.minutes),
        futureMinutes: '',
        legacyMonthlyVolume: ''
      }));
    return legacy.length ? legacy : [blankBenefit()];
  }

  function normalizeResourceRows(state, data) {
    state.systems = Array.isArray(data.systems) && data.systems.length
      ? data.systems.map(row => Object.assign(blankSystem(), row))
      : [Object.assign(blankSystem(), { name: String(data.form?.sysDetail || '') })];
    state.piiItems = Array.isArray(data.piiItems) && data.piiItems.length
      ? data.piiItems.map(row => Object.assign(blankPiiItem(), row))
      : [Object.assign(blankPiiItem(), { type: String(data.form?.piiDetail || '') })];
  }

  function normalizeDataSources(state, data) {
    const legacy = String(data.form?.dataSource || '').trim();
    state.dataSources = Array.isArray(data.dataSources) && data.dataSources.length
      ? data.dataSources.map(row => Object.assign(blankDataSource(), row))
      : [Object.assign(blankDataSource(), { name: legacy })];
  }

  function normalizeKmDocuments(state, data) {
    if (!Array.isArray(state.kmPrivateDetails)) state.kmPrivateDetails = [];
    state.kmDocuments = Array.isArray(data.kmDocuments) && data.kmDocuments.length
      ? data.kmDocuments.map(row => Object.assign(blankKmDocument(), row)) : [blankKmDocument()];
    let privateIndex = 0;
    state.kmDocuments.forEach(row => {
      if (row.source !== 'dept_private') return;
      const previous = state.kmPrivateDetails[privateIndex] || {};
      if (!String(row.owner || '').trim()) row.owner = String(previous.owner || '');
      if (!String(row.audience || '').trim()) row.audience = String(previous.audience || '');
      if (!String(row.frequency || '').trim()) row.frequency = String(previous.frequency || '');
      privateIndex++;
    });
  }

  function normalizeSituations(state, data) {
    state.situations = Array.isArray(data.situations) && data.situations.length
      ? data.situations.map(row => Object.assign(blankSituation(), row))
      : [Object.assign(blankSituation(), {
        situation: String(data.form?.situation || ''),
        frequency: String(data.form?.freq || '')
      })];
  }

  function isBranchEnabled() {
    return F.features?.enableWorkflowBranch !== false;
  }

  function blankBranchPath(label = '') {
    return { label, endsFlow: false, steps: [blankWorkflowStep()] };
  }

  function getBranchOwner(key, targetState = S) {
    if (key === undefined || key === null || key === '') return null;
    const raw = String(key);
    if (raw.includes(':')) {
      const [sStr, pStr, bStr] = raw.split(':');
      const parentBr = getBranchOwner(Number(sStr), targetState);
      return parentBr?.paths?.[Number(pStr)]?.steps?.[Number(bStr)]?.branch || null;
    }
    const sIdx = Number(raw);
    if (sIdx === -1) return targetState.workflowEntryBranch || null;
    return targetState.workflowSteps?.[sIdx]?.branch || null;
  }

  function setBranchOwner(key, brObj, targetState = S) {
    if (key === undefined || key === null || key === '') return false;
    const raw = String(key);
    if (raw.includes(':')) {
      const [sStr, pStr, bStr] = raw.split(':');
      const bs = getBranchOwner(Number(sStr), targetState)?.paths?.[Number(pStr)]?.steps?.[Number(bStr)];
      if (!bs) return false;
      if (brObj) bs.branch = brObj;
      else delete bs.branch;
      return true;
    }
    const sIdx = Number(raw);
    if (sIdx === -1) {
      targetState.workflowEntryBranch = brObj || null;
      return true;
    }
    const st = targetState.workflowSteps?.[sIdx];
    if (!st) return false;
    if (brObj) st.branch = brObj;
    else delete st.branch;
    return true;
  }

  function normalizeBranchObj(br, depth = 1) {
    if (!br || !Array.isArray(br.paths) || !br.paths.length) return null;
    return {
      kind: br.kind === 'parallel' ? 'parallel' : 'decision',
      condition: String(br.condition || ''),
      paths: br.paths.map((p) => ({
        label: String(p?.label ?? ''),
        endsFlow: Boolean(p?.endsFlow),
        steps: (Array.isArray(p?.steps) && p.steps.length ? p.steps : [blankWorkflowStep()]).map(bs => {
          const bStage = (bs?.stage === 'tobe_only' || bs?.stage === 'asis_only') ? bs.stage : 'both';
          const bItem = Object.assign(blankWorkflowStep(bStage), bs, { stage: bStage });
          if (!Array.isArray(bItem.roles)) bItem.roles = [];
          if (bItem.stage === 'asis_only') bItem.isAiAssisted = false;
          if (depth < 2 && bs?.branch) {
            const subBr = normalizeBranchObj(bs.branch, depth + 1);
            if (subBr) bItem.branch = subBr;
            else delete bItem.branch;
          } else {
            delete bItem.branch; // 最多支援 2 層分支
          }
          return bItem;
        })
      }))
    };
  }

  function normalizeWorkflowSteps(state, data) {
    const normOne = (s) => {
      const sStage = (s?.stage === 'tobe_only' || s?.stage === 'asis_only') ? s.stage : 'both';
      const item = Object.assign(blankWorkflowStep(sStage), s, { stage: sStage });
      if (!Array.isArray(item.roles)) {
        item.roles = typeof s?.role === 'string' && s.role.trim() ? [s.role.trim()] : [];
      }
      if (item.stage === 'asis_only') item.isAiAssisted = false;
      const normBr = normalizeBranchObj(s?.branch, 1);
      if (normBr) item.branch = normBr;
      else delete item.branch;
      return item;
    };

    state.workflowEntryBranch = normalizeBranchObj(data?.workflowEntryBranch, 1);

    if (Array.isArray(data.workflowSteps) && data.workflowSteps.length) {
      state.workflowSteps = data.workflowSteps.map(normOne);
    } else if (data.form && (data.form.flow || data.form.pain || data.form.aiPoint)) {
      state.workflowSteps = [Object.assign(blankWorkflowStep(), {
        name: '現行作業核心步驟',
        roles: (state.users || []).map(u => u.role).filter(Boolean),
        action: data.form.flow || '',
        pain: data.form.pain || '',
        frequency: state.situations?.[0]?.frequency || '',
        system: state.form.channel || '',
        isAiAssisted: true,
        aiHelp: data.form.aiPoint || '',
        manualWork: ''
      })];
    } else {
      state.workflowSteps = [blankWorkflowStep()];
    }
  }

  function computeWorkflowPainMap(steps = S.workflowSteps || [], entryBranch = S.workflowEntryBranch) {
    const byStep = new Map();
    const byCode = {};
    let n = 0;
    const check = (st, code) => {
      if (!st || st.stage === 'tobe_only') return;
      const p = String(st.pain || '').trim();
      if (!p || p === '無明顯痛點') return;
      n += 1;
      byStep.set(st, n);
      byCode[code] = n;
    };
    const walkBranch = (br, prefix) => {
      if (!br || !Array.isArray(br.paths)) return;
      br.paths.forEach((p, pi) => {
        const letter = String.fromCharCode(65 + pi);
        (p.steps || []).forEach((bs, bi) => {
          const bCode = `${prefix}-${letter}${bi + 1}`;
          check(bs, bCode);
          if (bs.branch && Array.isArray(bs.branch.paths)) {
            walkBranch(bs.branch, bCode);
          }
        });
      });
    };
    const branchOn = isBranchEnabled();
    if (branchOn && entryBranch) walkBranch(entryBranch, '0');
    (steps || []).forEach((s, idx) => {
      check(s, String(idx + 1));
      if (branchOn && s.branch) walkBranch(s.branch, String(idx + 1));
    });
    return { byStep, byCode, count: n };
  }

  // 統一把「入口分流＋主線＋最多 2 層支線」攤平，供區塊 3 摘要、區塊 4 效益帶入、結果頁、PPT 明細表共用
  function flattenWorkflowSteps(steps = S.workflowSteps || [], entryBranch = S.workflowEntryBranch) {
    const out = [];
    const branchOn = isBranchEnabled();
    const walkBranch = (br, mainIdx, isEntry, codePrefix, parentLabelPrefix = '') => {
      if (!br || !Array.isArray(br.paths)) return;
      const cond = String(br.condition || '').trim();
      const bKind = br.kind === 'parallel' ? 'parallel' : 'decision';
      br.paths.forEach((p, pi) => {
        if (p.skipPath) return;
        const letter = String.fromCharCode(65 + pi);
        const fallbackLbl = isEntry ? `入口 ${letter}` : (bKind === 'parallel' ? `項目 ${letter}` : `情境 ${letter}`);
        const pLabel = String(p.label || fallbackLbl).trim();
        const fullLabel = parentLabelPrefix ? `${parentLabelPrefix} → ${pLabel}` : pLabel;
        (p.steps || []).forEach((bs, bi) => {
          const bCode = codePrefix ? `${codePrefix}-${letter}${bi + 1}` : `入口${letter}${bi + 1}`;
          out.push({
            step: bs,
            code: bCode,
            displayTitle: `[${fullLabel}] ${bs.name || (isEntry ? bCode : `支線步驟 ${bCode}`)}`,
            isBranch: true,
            isEntryBranch: isEntry,
            branchKind: bKind,
            endsFlow: Boolean(p.endsFlow),
            mainIdx,
            pathIdx: pi,
            bStepIdx: bi,
            branchCondition: cond,
            branchLabel: fullLabel
          });
          if (bs.branch && Array.isArray(bs.branch.paths)) {
            walkBranch(bs.branch, mainIdx, isEntry, bCode, fullLabel);
          }
        });
      });
    };
    if (branchOn && entryBranch) walkBranch(entryBranch, -1, true, '');
    (steps || []).forEach((s, idx) => {
      const code = String(idx + 1);
      out.push({
        step: s,
        code,
        displayTitle: s.name || `步驟 ${code}`,
        isBranch: false,
        isEntryBranch: false,
        branchKind: '',
        endsFlow: false,
        mainIdx: idx,
        pathIdx: -1,
        bStepIdx: -1,
        branchCondition: '',
        branchLabel: ''
      });
      if (branchOn && s.branch) walkBranch(s.branch, idx, false, code);
    });
    return out;
  }

  function formatWorkflowSummaryText(steps = S.workflowSteps || [], entryBranch = S.workflowEntryBranch) {
    const branchOn = isBranchEnabled();
    const parts = [];
    const formatBr = (br, fallbackCond) => {
      const cond = (br.condition || '').trim() || (br.kind === 'parallel' ? '同時進行' : fallbackCond);
      const sep = br.kind === 'parallel' ? ' ＋ ' : ' ／ ';
      const pathStrs = br.paths.map((p, pi) => {
        const letter = String.fromCharCode(65 + pi);
        const lbl = (p.label || (br.kind === 'parallel' ? `項目${letter}` : `情境${letter}`)).trim();
        const bParts = [];
        (p.steps || []).forEach(bs => {
          const bn = (bs.name || '').trim();
          if (bn) bParts.push(bn);
          if (bs.branch && Array.isArray(bs.branch.paths) && bs.branch.paths.length) {
            bParts.push(formatBr(bs.branch, '依條件分流'));
          }
        });
        const bNames = bParts.join(' → ');
        return `${lbl}${bNames ? `：${bNames}` : ''}${p.endsFlow ? '(結束)' : ''}`;
      });
      return `【${cond}：${pathStrs.join(sep)}】`;
    };
    if (branchOn && entryBranch && Array.isArray(entryBranch.paths) && entryBranch.paths.length) {
      parts.push(formatBr(entryBranch, '不同入口同時進行'));
    }
    (steps || []).forEach((s) => {
      const name = (s.name || '').trim();
      if (name) {
        const tag = s.stage === 'tobe_only' ? '(AI後新增)' : (s.stage === 'asis_only' ? '(AI後省略)' : '');
        parts.push(name + tag);
      }
      if (branchOn && s.branch && Array.isArray(s.branch.paths) && s.branch.paths.length) {
        parts.push(formatBr(s.branch, '依條件分流'));
      }
    });
    return parts.join(' → ');
  }

  function syncWorkflowToState(targetState = S) {
    if (!targetState || !Array.isArray(targetState.workflowSteps)) return;
    const flat = flattenWorkflowSteps(targetState.workflowSteps, targetState.workflowEntryBranch);
    const painMap = computeWorkflowPainMap(targetState.workflowSteps, targetState.workflowEntryBranch);

    // 彙整 S.form.flow（僅含現行 As-Is 步驟，排除 tobe_only）
    targetState.form.flow = flat
      .filter(({ step: s }) => s.stage !== 'tobe_only')
      .map(({ step: s, code, isBranch, branchCondition, branchLabel }) => {
        const rList = Array.isArray(s.roles) ? [...s.roles] : [];
        if (s.roleCustom && s.roleCustom.trim() && !rList.includes(s.roleCustom.trim())) {
          rList.push(s.roleCustom.trim());
        }
        const rStr = rList.length ? `(執行：${rList.join('、')})` : '';
        const prefix = isBranch ? `  ↳ ${code}. [${branchCondition ? branchCondition + ' → ' : ''}${branchLabel}] ` : `${code}. `;
        const parts = [
          `${prefix}【${s.name || '步驟 ' + code}】${rStr}`,
          s.action ? `：${s.action}` : '',
          s.frequency ? ` [頻率: ${s.frequency}]` : '',
          s.system ? ` [使用系統: ${s.system}]` : ''
        ].filter(Boolean).join('');
        return parts;
      }).join('\n');

    // 彙整 S.form.pain（與右側流程圖痛點 1、痛點 2 編號完全一致，且排除「無明顯痛點」與 tobe_only）
    targetState.form.pain = flat
      .filter(({ step: s }) => s.stage !== 'tobe_only' && s.pain && s.pain.trim() && s.pain.trim() !== '無明顯痛點')
      .map(({ step: s, code }) => {
        const pNum = painMap.byStep.get(s);
        const label = pNum ? `痛點 ${pNum}` : `步驟 ${code}`;
        return `${label}(${s.name || '未命名'})：${s.pain.trim()}`;
      })
      .join('\n');

    // 彙整 S.form.aiPoint
    targetState.form.aiPoint = flat
      .filter(({ step: s }) => s.isAiAssisted && ((s.aiHelp && s.aiHelp.trim()) || (s.manualWork && s.manualWork.trim())))
      .map(({ step: s, code }) => {
        const bits = [];
        if (s.aiHelp && s.aiHelp.trim()) bits.push(`AI協助：${s.aiHelp.trim()}`);
        if (s.manualWork && s.manualWork.trim()) bits.push(`人員作業：${s.manualWork.trim()}`);
        return `• 步驟 ${code} (${s.name || '未命名'}): ${bits.join('；')}`;
      })
      .join('\n');

    // 彙整 S.situations
    const nonBlank = flat.filter(({ step: s }) => s.frequency && s.frequency.trim());
    if (nonBlank.length) {
      targetState.situations = nonBlank.map(({ step: s, code }) => ({
        situation: `步驟 ${code}：${s.name || '現行作業'}${s.action ? `(${s.action})` : ''}`,
        frequency: s.frequency
      }));
    }
  }

  let saveTimer = null;
  let demoMode = false;
  function updateAutosaveHint() {
    const el = $('#v5AutosaveHint');
    if (!el) return;
    if (demoMode) {
      el.textContent = '唯讀預覽(不覆寫草稿)';
      return;
    }
    if (S && S.updatedAt) {
      const t = new Date(S.updatedAt);
      if (!Number.isNaN(t.getTime())) {
        const hh = String(t.getHours()).padStart(2, '0');
        const mm = String(t.getMinutes()).padStart(2, '0');
        el.textContent = `已暫存 ${hh}:${mm} ✓`;
        return;
      }
    }
    el.textContent = '本機自動暫存';
  }
  function saveNow() {
    clearTimeout(saveTimer);
    saveTimer = null;
    if (demoMode) return true;
    if (current() === 'wwwww' && typeof syncWorkflowToState === 'function') {
      syncWorkflowToState();
    }
    S.updatedAt = new Date().toISOString();
    try {
      localStorage.setItem(STORE_KEY, JSON.stringify(S));
      updateAutosaveHint();
      document.dispatchEvent(new CustomEvent('fapgt:saved', { detail: { state: S } }));
      return true;
    } catch (e) {
      document.dispatchEvent(new CustomEvent('fapgt:storage-error', { detail: { error: e } }));
      return false;
    }
  }
  function save() {
    if (demoMode) return;
    S.updatedAt = new Date().toISOString();
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => { saveNow(); }, 150);
  }

  const current = () => S.history[S.history.length - 1] || null;
  let introMode = !new URLSearchParams(location.search).has('skipIntro'); // 每次重整頁面先顯示首頁（可透過 ?skipIntro=1 跳過）
  function go(id) { introMode = false; S.history.push(id); save(); render(true); }
  function back() { S.history.pop(); if (!S.history.length) introMode = true; save(); render(true); }
  function ensureWorkflowStageExpanded(targetEl) {
    if (!targetEl) return;
    const card = targetEl.classList?.contains('workflow-stage-card') || targetEl.classList?.contains('v4-flow-canvas-card')
      ? targetEl
      : targetEl.closest?.('.workflow-stage-card, .v4-flow-canvas-card');
    if (card && card.classList.contains('is-collapsed')) {
      const sNum = card.dataset.workflowStage;
      if (sNum) {
        S._wCollapsed = S._wCollapsed || {};
        S._wCollapsed[sNum] = false;
      }
      card.classList.remove('is-collapsed');
      const toggleBtn = card.querySelector('[data-act="toggle-w-stage"]');
      if (toggleBtn) toggleBtn.textContent = '收合';
      const studio = card.closest?.('.v3-flow-studio');
      studio?.querySelectorAll('.is-panel-collapsed').forEach(p => p.classList.remove('is-panel-collapsed'));
    }
    const sec = targetEl.classList?.contains('v5-collapsible-sec')
      ? targetEl
      : targetEl.closest?.('.v5-collapsible-sec');
    if (sec && sec.classList.contains('is-collapsed')) {
      const grp = sec.dataset.secGroup;
      const key = sec.dataset.secKey;
      if (grp && key) {
        S._secCollapsed = S._secCollapsed || {};
        S._secCollapsed[grp] = S._secCollapsed[grp] || {};
        S._secCollapsed[grp][key] = false;
      }
      sec.classList.remove('is-collapsed');
      const btn = sec.querySelector('[data-act="toggle-sec-collapse"]');
      if (btn) btn.textContent = '收合';
      const studio = sec.closest?.('.v3-section-studio');
      studio?.querySelectorAll('.is-panel-collapsed').forEach(p => p.classList.remove('is-panel-collapsed'));
    }
    const ocrCard = targetEl.classList?.contains('ocr-doc-card')
      ? targetEl
      : targetEl.closest?.('.ocr-doc-card');
    if (ocrCard && ocrCard.classList.contains('is-collapsed')) {
      const toggle = ocrCard.querySelector('[data-act="toggle-ocr-verify-card"], [data-act="toggle-ocr-card"], [data-act="toggle-doc-card"], .ocr-doc-toggle');
      if (toggle) toggle.click();
      else ocrCard.classList.remove('is-collapsed');
    }
    const det = targetEl.tagName === 'DETAILS' ? targetEl : targetEl.closest?.('details');
    if (det && !det.open) det.open = true;
  }

  function hasScenarioSpecificContent() {
    const hasUsers = Boolean(S.form?.allBankStaff) || (Array.isArray(S.users) && S.users.some(u => String(u.role || '').trim() || String(u.task || '').trim()));
    const hasWorkflow = Array.isArray(S.workflowSteps) && S.workflowSteps.some(s =>
      String(s.name || '').trim() || String(s.action || '').trim() || String(s.pain || '').trim() ||
      String(s.aiHelp || '').trim() || String(s.manualWork || '').trim()
    );
    const hasBenefits = Array.isArray(S.benefits) && S.benefits.some(b =>
      String(b.task || '').trim() || b.currentMinutes || b.futureMinutes
    );
    const hasQualitativeBenefit = Boolean(String(S.form.benefit || '').trim().length >= 5);
    const hasOutputOrChannel = Boolean(
      // form.flow 由步驟自動組出（空白時也有「1. 【步驟 1】」），已由 hasWorkflow 判斷，不列入以免空白表單誤跳確認框
      String(S.form.output || '').trim() || String(S.form.channel || '').trim() ||
      String(S.form.pain || '').trim() || String(S.form.aiPoint || '').trim()
    );
    const hasOcr = Boolean(
      (S.ocr && S.ocr.isExpansion) ||
      (S.ocr && S.ocr.docs && S.ocr.docs.some(d => String(d.name || '').trim())) ||
      (S.ocr && S.ocr.newDocuments && S.ocr.newDocuments.some(d => String(d.name || '').trim())) ||
      (S.ocr && S.ocr.previousDocuments && S.ocr.previousDocuments.some(d => String(d.name || '').trim()))
    );
    const hasKm = Boolean(
      (S.kmDocuments && S.kmDocuments.some(k => String(k.name || '').trim())) ||
      (S.form.kmInterface && S.form.kmInterface.trim())
    );
    const m = S.mentor || {};
    const hasMentor = Boolean(
      ['stage1Goal', 'stage2Materials', 'stage3Training', 'stage4Review', 'courseTopic', 'courseCount', 'materialOther', 'trainFreqYearly', 'trainPeoplePerPeriod', 'trainTimesPerPerson', 'trainAvgMinutes'].some(k => String(m[k] ?? '').trim() !== '')
      || (Array.isArray(m.materialTypes) && m.materialTypes.length > 0)
    );
    const hasAttachments = Array.isArray(S.attachments) && S.attachments.some(a => (a.images && a.images.length) || String(a.title || '').trim());
    return hasUsers || hasWorkflow || hasBenefits || hasQualitativeBenefit || hasOutputOrChannel || hasOcr || hasKm || hasMentor || hasAttachments;
  }

  function getCurrentScenarioKey() {
    if (S._activeScenarioKey) return S._activeScenarioKey;
    const formatted = formatScenarioKey(S.choices?.scenario);
    return formatted || null;
  }

  function preserveScenarioDraft(scenarioKey) {
    const key = formatScenarioKey(scenarioKey || getCurrentScenarioKey());
    if (!key) return;
    S.scenarioDrafts = S.scenarioDrafts || {};
    if (!hasScenarioSpecificContent() && S.scenarioDrafts[key]) return;
    S.scenarioDrafts[key] = {
      users: JSON.parse(JSON.stringify(S.users || [])),
      benefits: JSON.parse(JSON.stringify(S.benefits || [])),
      dataSources: JSON.parse(JSON.stringify(S.dataSources || [])),
      workflowEntryBranch: S.workflowEntryBranch ? JSON.parse(JSON.stringify(S.workflowEntryBranch)) : null,
      workflowSteps: JSON.parse(JSON.stringify(S.workflowSteps || [])),
      ocr: JSON.parse(JSON.stringify(S.ocr || {})),
      kmDocuments: JSON.parse(JSON.stringify(S.kmDocuments || [])),
      situations: JSON.parse(JSON.stringify(S.situations || [])),
      attachments: JSON.parse(JSON.stringify(S.attachments || [])),
      systems: JSON.parse(JSON.stringify(S.systems || [])),
      piiItems: JSON.parse(JSON.stringify(S.piiItems || [])),
      mentor: JSON.parse(JSON.stringify(S.mentor || blankMentor())),
      form: {
        allBankStaff: Boolean(S.form.allBankStaff),
        flow: S.form.flow,
        pain: S.form.pain,
        aiPoint: S.form.aiPoint,
        benefit: S.form.benefit,
        output: S.form.output,
        channel: S.form.channel,
        hasSys: S.form.hasSys,
        sysDetail: S.form.sysDetail,
        hasPII: S.form.hasPII,
        piiDetail: S.form.piiDetail,
        hasBudget: S.form.hasBudget,
        budgetInfo: S.form.budgetInfo,
        annualFteCost: S.form.annualFteCost,
        kmInterface: S.form.kmInterface,
        kmInterfaceOther: S.form.kmInterfaceOther,
        kmPlatformOther: S.form.kmPlatformOther,
        kmOtherSource: S.form.kmOtherSource
      },
      kmChoices: {
        kmUserScope: S.choices?.kmUserScope || '',
        kmDocType: S.choices?.kmDocType || '',
        kmPlatform: S.choices?.kmPlatform || '',
        km_sources: Array.isArray(S.choices?.km_sources) ? [...S.choices.km_sources] : [],
        km3: S.choices?.km3 || ''
      }
    };
  }

  function restoreScenarioDraft(scenarioKey) {
    const key = formatScenarioKey(scenarioKey);
    if (!key || !S.scenarioDrafts || !S.scenarioDrafts[key]) return false;
    const draft = S.scenarioDrafts[key];
    if (Array.isArray(draft.users) && draft.users.length) S.users = draft.users.map(u => Object.assign(blankUser(), u));
    if (Array.isArray(draft.benefits) && draft.benefits.length) S.benefits = normalizeBenefits({ benefits: draft.benefits });
    if (Array.isArray(draft.dataSources) && draft.dataSources.length) S.dataSources = draft.dataSources.map(r => Object.assign(blankDataSource(), r));
    if (Array.isArray(draft.workflowSteps) && draft.workflowSteps.length) {
      normalizeWorkflowSteps(S, {
        workflowEntryBranch: draft.workflowEntryBranch ? JSON.parse(JSON.stringify(draft.workflowEntryBranch)) : null,
        workflowSteps: JSON.parse(JSON.stringify(draft.workflowSteps))
      });
      syncWorkflowToState(S);
    }
    if (draft.form) Object.assign(S.form, draft.form);
    S.form.allBankStaff = Boolean(S.form.allBankStaff);
    if (draft.mentor && typeof draft.mentor === 'object') {
      S.mentor = Object.assign(blankMentor(), JSON.parse(JSON.stringify(draft.mentor)));
      S.mentor.materialTypes = Array.isArray(S.mentor.materialTypes) ? S.mentor.materialTypes.map(x => String(x || '')) : [];
    }
    if (draft.ocr && Object.keys(draft.ocr).length) {
      S.ocr = normalizeOcrState(JSON.parse(JSON.stringify(draft.ocr)), S.form, S.benefits);
    }
    if (Array.isArray(draft.kmDocuments) && draft.kmDocuments.length) S.kmDocuments = draft.kmDocuments.map(r => Object.assign(blankKmDocument(), r));
    if (Array.isArray(draft.situations) && draft.situations.length) S.situations = draft.situations.map(r => Object.assign(blankSituation(), r));
    if (Array.isArray(draft.attachments)) normalizeAttachments(S, { attachments: draft.attachments });
    if (Array.isArray(draft.systems) && draft.systems.length) S.systems = draft.systems.map(r => Object.assign(blankSystem(), r));
    if (Array.isArray(draft.piiItems) && draft.piiItems.length) S.piiItems = draft.piiItems.map(r => Object.assign(blankPiiItem(), r));
    if (draft.kmChoices) {
      if (draft.kmChoices.kmUserScope) S.choices.kmUserScope = draft.kmChoices.kmUserScope;
      if (draft.kmChoices.kmDocType) S.choices.kmDocType = draft.kmChoices.kmDocType;
      if (draft.kmChoices.kmPlatform) S.choices.kmPlatform = draft.kmChoices.kmPlatform;
      if (draft.kmChoices.km_sources && draft.kmChoices.km_sources.length) S.choices.km_sources = [...draft.kmChoices.km_sources];
      if (draft.kmChoices.km3) S.choices.km3 = draft.kmChoices.km3;
    }
    return true;
  }

  function clearPreviousScenario(prevScenarioKey) {
    preserveScenarioDraft(prevScenarioKey || getCurrentScenarioKey());
    const fresh = blankState();
    const basicKeys = ['projectName', 'division', 'dept', 'section', 'name', 'ext', 'email',
      'useSameUnit', 'useDivision', 'useDept', 'useSection', 'useTesterName', 'useTesterExt', 'useTesterEmail'];
    const basicForm = Object.fromEntries(basicKeys.map(key => [key, S.form[key]]));
    basicForm.useUnits = Array.isArray(S.form.useUnits) ? JSON.parse(JSON.stringify(S.form.useUnits)) : [blankUseUnit()];
    const preservedChoices = {};
    if (S.choices && S.choices.scenario) {
      preservedChoices.scenario = Array.isArray(S.choices.scenario)
        ? [...S.choices.scenario]
        : S.choices.scenario;
    }
    Object.assign(S, {
      form: {
        ...fresh.form,
        ...basicForm,
        flow: '',
        pain: '',
        aiPoint: '',
        benefit: '',
        output: '',
        channel: ''
      },
      users: fresh.users,
      benefits: fresh.benefits,
      dataSources: fresh.dataSources,
      workflowEntryBranch: null,
      workflowSteps: fresh.workflowSteps,
      mentor: fresh.mentor,
      attachments: fresh.attachments,
      systems: fresh.systems,
      piiItems: fresh.piiItems,
      choices: preservedChoices,
      ocr: fresh.ocr,
      kmPrivateDetails: fresh.kmPrivateDetails,
      kmDocuments: fresh.kmDocuments,
      situations: fresh.situations,
      _pendingOutcome: ''
    });
    // 保留 IndexedDB 內圖片以便切回原場景時能完整還原位置示意圖與附件（僅於重新開始填寫時清除）
    save();
  }

  /* 依走過的路徑累積判斷結果 */
  function derived() {
    const d = {};
    S.history.forEach(id => {
      const node = N[id];
      if (node && node.type === 'choice') {
        if (id === 'scenario' && Array.isArray(S.choices[id])) {
          const selected = S.choices[id];
          const chosenOpts = (node.options || []).filter(o => selected.includes(o.id));
          d.scenarioCodes = chosenOpts.map(o => o.set?.scenarioCode).filter(Boolean);
          d.scenarios = chosenOpts.map(o => o.set?.scenario).filter(Boolean);
          if (chosenOpts.length === 1) {
            Object.assign(d, chosenOpts[0].set || {});
          } else if (chosenOpts.length > 1) {
            d.scenario = chosenOpts.map(o => o.set?.scenario || o.label).join(' ＋ ');
            d.scenarioCode = d.scenarioCodes[0] || '09';
            d.route = 'PoC 驗測(複合型需求)';
            d.isMultiScenario = true;
          }
        } else {
          const opt = (node.options || []).find(o => o.id === S.choices[id]);
          if (opt && opt.set) Object.assign(d, opt.set);
        }
      } else if (node && node.type === 'multi_choice') {
        const selected = Array.isArray(S.choices[id]) ? S.choices[id] : [];
        (node.options || []).filter(o => selected.includes(o.id)).forEach(o => {
          if (o.set) Object.assign(d, o.set);
        });
      }
    });
    if (S.choices && (S.choices.kmUserScope || S.choices.kmScope === '純知識檢索')) {
      const isDept = S.choices.kmUserScope === 'dept';
      const docType = S.choices.kmDocType;
      const platform = S.choices.kmPlatform;
      if (!isDept && docType === 'faq_excel' && platform === 'fubon_teams') {
        d.kmType = '公開 FAQ(富幫手)'; d.fastTrack = 'faq'; d.route = '請洽資訊總部 IT 詢問富幫手使用方式';
      } else {
        d.kmType = isDept ? 'KM2.0 專用型需求評估' : 'KM2.0 通用型需求評估';
        d.fastTrack = 'km2';
        d.kmSourcePrivate = isDept ? '是' : '否';
        d.route = isDept ? '下載 KM2.0 專用型需求評估表並向智金處提案' : '下載 KM2.0 通用型需求評估表並向智金處提案';
      }
      if (S.form.kmDrawioNotice) {
        d.kmDrawioNotice = S.form.kmDrawioNotice;
      }
    }
    if (S.history.includes('ocr')) d.ocr = ocrEval();
    if (S.history.includes('wwwww')) d.w = wEval();
    return d;
  }

  /* ================= 效益試算與核心檢核引擎（已抽離至 js/calc_validation.js） ================= */
  const {
    benefitPeriods, overallPeriods, MAX_OCR_DOC_VOL, MAX_OCR_PAGES, MAX_FTE_UNIT_COST, MAX_API_COST, MAX_PRIOR_FTE, isStrictPositiveIntStr, isFiniteNonNeg, isFinitePositive, benefitCalc, benefitPptRowTexts, totalUserFte, ocrDocUnitCost, totalOcrCost, ocrCostCoverageText, totalExternalSystemCost, monthlyCasesState, totalMonthlyCases, ocrApiCostSummaryText, ocrDocSystemSummary, buildStructuredBenefitText, fteImpactText, fteStatusInfo, userRowsMissing, validateUserRows, validateBenefitRows, docPass, ocrDocCategory, ocrDocCompletionInfo, validateOcrDocs, validateProjectNameValue, getResourceMissingItems, getOcrVerifyIssues, validateOcrVerify, validateOcrExpansionFields, ocrEval, selectedKmSources, selectedKmSourceLabels, kmSourceLabel, kmDocumentsText, isValidExternalUrl, kmDocumentsValid, situationsSummaryText, workflowStepsEval, wEval, lampText, initStepFormGuidance,
    isSysNeededValue, isSysNoneValue, isPiiYesValue, isPiiNoValue, hasMentorScenario, isMentorExclusive, mentorStudentBenefit, mentorEval, computeDraftCompletionRatio, MENTOR_MATERIAL_OPTIONS
  } = window.FAPGT_MODS.createCalcValidation({
    F, N, $, $$, fmtN, getState: () => S, getIntroMode: () => introMode,
    flattenWorkflowSteps, current, dataSourcesStatus: () => dataSourcesStatus(), toast
  });

  /* ================= 繪製畫面 ================= */
  const SHOW_PAGE_ID = true; // 每頁右上角顯示唯一頁面編號，方便團隊溝通對照

  let lastRenderedId = null; // 判斷是否剛進入某頁（用於一般需求頁自動收合）
  let wEntering = false;
  function render(scrollTop) {
    const id = introMode ? null : current();
    wEntering = id !== lastRenderedId;
    lastRenderedId = id;
    const node = id ? N[id] : null;
    renderStepper(node);
    const view = $('#view');
    $('.layout').classList.toggle('is-result', !!node && node.type === 'outcome');
    const pageId = !node ? '' : visiblePageId(id, node);
    window.FAPGT_INTEGRATIONS?.trackPage?.(pageId || 'HOME');
    updateAutosaveHint();
    const topHomeBtn = node
      ? `<button class="btn-ghost v5-top-home-btn" data-act="home" type="button" title="回到首頁(目前填寫進度會自動保留)">🏠 回首頁</button>`
      : '';
    const badgeHtml = topHomeBtn
      ? `<div class="v5-top-right-tools">${topHomeBtn}</div>`
      : '';
    const footerEl = $('#footer');
    if (footerEl) {
      const pidHtml = (SHOW_PAGE_ID && pageId)
        ? ` ｜ <span class="v5-footer-pid" title="點擊可複製頁面代號 [${esc(pageId)}]" data-act="copy-page-id">${esc(pageId)}</span>`
        : '';
      footerEl.innerHTML = `${esc(F.meta.org)}｜${esc(F.meta.version)}${pidHtml}`;
    }
    
    clearPreviewUrls();
    if (!node) view.innerHTML = badgeHtml + viewIntro();
    else if (id === 'start') view.innerHTML = badgeHtml + viewStart(node);
    else if (node.type === 'form') view.innerHTML = badgeHtml + viewForm(node);
    else if (node.type === 'km_eval' || id === 'km1') view.innerHTML = badgeHtml + viewKmEval(node);
    else if (node.type === 'choice') view.innerHTML = badgeHtml + viewChoice(id, node);
    else if (node.type === 'multi_choice') view.innerHTML = badgeHtml + viewMultiChoice(id, node);
    else if (node.type === 'ocr') {
      ensureOcrFlowGroups(S.ocr);
      syncFlowGroupsToDocs();
      view.innerHTML = badgeHtml + viewOcr(node);
    }
    else if (node.type === 'ocr_verify') view.innerHTML = badgeHtml + viewOcrVerify(node);
    else if (node.type === 'wwwww') view.innerHTML = badgeHtml + viewW(node);
    else if (node.type === 'km_benefit') view.innerHTML = badgeHtml + viewKmBenefit(node);
    else if (node.type === 'outcome') view.innerHTML = badgeHtml + viewOutcome(id, node);

    bind(id, node);

    // 知識檢索單頁精靈按鈕事件（Draw.io 官方邏輯 + 自訂入口介面）
    $$('[data-km-step="1"]', view).forEach(el => el.addEventListener('click', () => {
      const val = el.dataset.val;
      const prev = S.choices.kmUserScope;
      S.choices.kmUserScope = val;
      if (val !== prev) {
        S.choices.kmDocType = null;
        S.choices.kmPlatform = null;
      }
      save(); render();
    }));

    $$('[data-km-step="2"]', view).forEach(el => el.addEventListener('click', () => {
      const val = el.dataset.val;
      const prev = S.choices.kmDocType;
      S.choices.kmDocType = val;
      if (val !== prev) {
        S.choices.kmPlatform = null;
      }
      save(); render();
    }));

    $$('[data-km-step="3"]', view).forEach(el => el.addEventListener('click', () => {
      const val = el.dataset.val;
      S.choices.kmPlatform = val;
      save(); render();
      if (val === 'other') {
        const inp = $('#kmPlatformOtherInput', view);
        if (inp) inp.focus();
      }
    }));

    $('#kmPlatformOtherInput', view)?.addEventListener('input', e => {
      const val = e.target.value;
      S.form.kmPlatformOther = val;
      save();
      const customName = val.trim();
      const btn = $('[data-act="km-submit"]', view);
      if (btn && S.choices.kmPlatform === 'other') {
        if (customName) {
          btn.disabled = false;
          btn.textContent = '下一步 →';
        } else {
          btn.disabled = true;
          btn.textContent = '下一步 →';
        }
      }
      const alertEl = $('.km-decision-alert', view);
      if (alertEl && S.choices.kmPlatform === 'other') {
        alertEl.innerHTML = '⚠ <b>權限與系統串接提醒</b>：後續需另行提報權限設計與系統串接。';
      }
    });

    $('[data-act="km-back"]', view)?.addEventListener('click', () => {
      back();
    });

    $('[data-act="km-submit"]', view)?.addEventListener('click', e => {
      const act = e.currentTarget.dataset.target;
      if (act === 'go_out_faq') {
        S.choices.kmType = '公開 FAQ(富幫手)';
        S.form.fastTrack = 'faq';
        S.form.route = '請洽資訊總部 IT 詢問富幫手使用方式';
        go('out_faq');
      } else if (act === 'go_km_benefit') {
        const isDept = S.choices.kmUserScope === 'dept';
        S.choices.kmType = isDept ? 'KM2.0 專用型需求評估' : 'KM2.0 通用型需求評估';
        S.form.fastTrack = 'km2';
        S.form.kmSourcePrivate = isDept ? '是' : '否';
        S.form.route = isDept ? '下載 KM2.0 專用型需求評估表並向智金處提案' : '下載 KM2.0 通用型需求評估表並向智金處提案';

        const p = S.choices.kmPlatform;
        if (p === 'fubon_teams') S.form.kmInterface = '富幫手 (Microsoft Teams)';
        else if (p === 'km_platform') S.form.kmInterface = 'KM 知識檢索平台';
        else if (p === 'dept_teams') S.form.kmInterface = '處部專屬 TEAMS';
        else if (p === 'core_sys') S.form.kmInterface = '原行內系統 (如業管系統)';
        else if (p === 'unsure_suggest') S.form.kmInterface = '待智金處建議合適入口';
        else if (p === 'other') {
          const customName = (S.form.kmPlatformOther || '').trim();
          S.form.kmInterface = customName ? `其他(${customName})` : '其他(自行輸入)';
          S.form.kmInterfaceOther = customName;
        }

        if (isDept) {
          S.choices.km_sources = ['dept_private', 'bank_docs', 'eip_docs', 'external_web'];
        } else {
          S.choices.km_sources = ['bank_docs', 'eip_docs', 'external_web'];
        }

        const notices = [];
        if (p === 'dept_teams' || p === 'core_sys' || p === 'other') {
          notices.push('另需另外申請權限設計／系統串接');
        } else if (isDept && p === 'km_platform') {
          notices.push('送案受理確認：送交智能應用科或智能科技科評估受理');
        }
        if (S.choices.kmDocType === 'docs_with_web') {
          notices.push('含外部／其他網站查詢需求，後續需評估網頁擷取或串接可行性');
        }
        S.form.kmDrawioNotice = notices.join('；');

        // 若前頁勾選「需另外查詢其他網站」，自動承接到下一頁並預建一筆外部網站卡片
        let autoAddedWebCard = false;
        if (S.choices.kmDocType === 'docs_with_web') {
          const defaultInnerSrc = isDept ? 'dept_private' : 'bank_docs';
          if (!Array.isArray(S.kmDocuments) || !S.kmDocuments.length) {
            S.kmDocuments = [blankKmDocument()];
          }
          if (!S.kmDocuments[0].source) S.kmDocuments[0].source = defaultInnerSrc;
          const hasWebRow = S.kmDocuments.some(r => r.source === 'external_web');
          if (!hasWebRow) {
            const webRow = blankKmDocument();
            webRow.source = 'external_web';
            S.kmDocuments.push(webRow);
            autoAddedWebCard = true;
          }
        }

        save();
        go('km_benefit');
        if (autoAddedWebCard) {
          toast('已依前頁選擇自動為您新增一筆「外部網站」填寫卡，請直接填入網址');
        }
      }
    });

    // 介面選擇切換「其他」輸入框
    $$('input[name="kmInterface"]', view).forEach(el => el.addEventListener('change', () => {
      const wrap = $('#kmInterfaceOtherWrap', view);
      if (wrap) wrap.hidden = !String(el.value || '').startsWith('其他');
    }));
    $('[data-k="kmInterfaceOther"]', view)?.addEventListener('input', e => {
      S.form.kmInterfaceOther = e.target.value;
      save();
    });

    if (node?.type === 'wwwww' || node?.type === 'ocr') hydrateAttachmentPreviews();
    renderSide(id, node);
    renderSidebarOutline(node);
    updateV5NavStatus();
    initStepFormGuidance();
    syncAutoGrowTextareas(view);
    document.dispatchEvent(new CustomEvent('fapgt:render', { detail: { id, node, introMode, pageId, view, demoMode } }));
    if (scrollTop) window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function autoGrowTextarea(el) {
    if (!el || el.tagName !== 'TEXTAREA' || el.offsetParent === null) return;
    const minH = el.classList.contains('auto-grow-ta') ? 34 : 56;
    el.style.height = 'auto';
    el.style.height = Math.max(minH, Math.min(el.scrollHeight + 2, 420)) + 'px';
  }
  function batchAutoGrowTextareas(root) {
    if (!root) return;
    const visible = $$('textarea', root).filter(el => el.offsetParent !== null);
    if (!visible.length) return;
    // 讀寫分離批次計算，避免 N 次強制同步版面重排 (Forced Reflow)
    for (let i = 0; i < visible.length; i++) visible[i].style.height = 'auto';
    const heights = visible.map(el => {
      const minH = el.classList.contains('auto-grow-ta') ? 34 : 56;
      return Math.max(minH, Math.min(el.scrollHeight + 2, 420));
    });
    for (let i = 0; i < visible.length; i++) visible[i].style.height = heights[i] + 'px';
  }
  let _autoGrowRaf = 0;
  function scheduleAutoGrowAndFit(root, fitPreview = false) {
    if (_autoGrowRaf) cancelAnimationFrame(_autoGrowRaf);
    const run = () => {
      _autoGrowRaf = 0;
      batchAutoGrowTextareas(root || $('#view'));
      if (fitPreview) window.FAPGT_FIT_FLOW_PREVIEW?.();
    };
    if (typeof requestAnimationFrame === 'function') _autoGrowRaf = requestAnimationFrame(run);
    else run();
  }
  function syncAutoGrowTextareas(root) {
    if (!root) return;
    scheduleAutoGrowAndFit(root, true);
    if (!window._fapgtResizeBound) {
      window._fapgtResizeBound = true;
      let _rt = null;
      window.addEventListener('resize', () => {
        clearTimeout(_rt);
        _rt = setTimeout(() => {
          batchAutoGrowTextareas($('#view') || document);
          window.FAPGT_FIT_FLOW_PREVIEW?.();
        }, 120);
      });
    }
    if (!root._hasAutoGrowListener) {
      root._hasAutoGrowListener = true;
      root.addEventListener('input', (e) => {
        if (e.target && e.target.tagName === 'TEXTAREA') autoGrowTextarea(e.target);
        if (e.target && e.target.dataset?.uk === 'role') {
          const rIdx = e.target.dataset.u;
          const titleEl = root.querySelector(`[data-role-title-idx="${rIdx}"]`);
          if (titleEl) titleEl.textContent = e.target.value.trim() || `角色 ${Number(rIdx) + 1}(待填寫)`;
        }
      });
    }
  }

  function noFastTrack() {
    return S.history.includes('wwwww') && !S.history.some(h => N[h]?.stage === 2);
  }

  function onlyFastTrack() {
    return S.history.some(h => N[h]?.stage === 2) && !S.history.includes('wwwww');
  }

  function activeStages(node) {
    const isOutcome = !!node && node.type === 'outcome';
    const skippedBasic = isOutcome && !S.history.includes('start');
    return F.stages
      .map((name, stage) => ({ name, stage }))
      .map(s => ({
        ...s,
        na: skippedBasic && [2, 3].includes(s.stage) && !S.history.some(h => N[h]?.stage === s.stage)
      }));
  }

  function visibleStep(node) {
    if (!node) return 0;
    const outcomeStage = Math.max(0, (F.stages || []).length - 1);
    const curStage = node.type === 'outcome' ? outcomeStage : node.stage;
    const list = activeStages(node);
    const idx = list.findIndex(s => s.stage === curStage);
    return idx >= 0 ? idx + 1 : curStage + 1;
  }

  function visiblePageId(id, node) {
    if (!id || !node?.pageId) return '';
    return node.pageId;
  }

  function renderStepper(node) {
    const isIntro = !node || introMode;
    document.body.classList.toggle('is-intro-mode', isIntro);
    const stepsWrap = $('#v5SidebarStepsWrap');
    if (stepsWrap) stepsWrap.hidden = isIntro;

    const progBox = $('#v3OverallProgress');
    if (progBox) {
      progBox.hidden = true;
      progBox.innerHTML = '';
    }

    if (isIntro) {
      $('#stepper').innerHTML = '';
      renderSidebarOutline(null);
      return;
    }

    const outcomeStage = Math.max(0, (F.stages || []).length - 1);
    const cur = node.type === 'outcome' ? outcomeStage : node.stage;
    const visited = new Set(S.history.map(h => N[h] && (N[h].type === 'outcome' ? outcomeStage : N[h].stage)));
    const stages = activeStages(node);
    $('#stepper').innerHTML = stages.map(({ name, stage, na }, i) => {
      if ((na || (stage < cur && !visited.has(stage))) && stage !== cur) {
        return `<li class="is-na" data-stage="${stage}" title="本案無需此步驟">${i + 1}<span>. ${esc(name)}</span></li>`;
      }
      let cls = '';
      const isDone = stage < cur && visited.has(stage);
      if (stage === cur) cls = 'active';
      else if (isDone) cls = 'done is-clickable';
      else if (stage < cur) cls = 'skipped';
      const doneAttrs = isDone ? `role="button" tabindex="0" aria-label="返回第 ${i + 1} 步驟：${esc(name)}" title="點擊返回此步驟修改"` : '';
      return `<li class="${cls}" data-stage="${stage}" ${doneAttrs}>${i + 1}<span>. ${esc(name)}</span></li>`;
    }).join('');

    renderSidebarOutline(node);
  }

  function renderSidebarOutline(node) {
    const box = $('#v3SidebarOutline');
    if (!box) return;
    const curId = current();
    if (!node || introMode) {
      box.hidden = true;
      box.innerHTML = '';
      return;
    }
    let items = [];
    if (curId === 'wwwww') {
      const validUsers = (S.users || []).filter(u => (u.role || '').trim());
      const validSteps = (S.workflowSteps || []).filter(s => (s.name || '').trim());
      const tot = totalUserFte();
      const isMentorExcl = isMentorExclusive();
      const isMentor = hasMentorScenario();
      const mEval = isMentor ? mentorEval() : null;
      const stu = isMentor ? mentorStudentBenefit() : null;
      const stepsDone = validSteps.length > 0 && validSteps.every(s => s.stage === 'tobe_only'
        ? Boolean((s.name || '').trim())
        : Boolean((s.name || '').trim() && (s.stage === 'asis_only' || !s.isAiAssisted || (s.aiHelp || '').trim())));
      const sec2Done = isMentorExcl
        ? Boolean(mEval?.complete)
        : (stepsDone && (!isMentor || (mEval?.courseMissing || []).length === 0));
      const sec3Done = !(stu?.isPartial) && (tot.validRows > 0 || Boolean(stu?.isValid) || (S.form.benefit || '').trim().length >= 10);
      items = [
        { target: 'v3-sec-1', num: '1', label: '誰做這件事', done: Boolean(S.form?.allBankStaff) || (validUsers.length > 0 && validUsers.every(u => u.unit && u.role && u.count)) },
        { target: isMentorExcl ? 'mentorStageOverview' : 'v3-sec-2', num: '2', label: isMentorExcl ? '4 階段與課程資料' : '現況與 AI 協助', done: sec2Done },
        { target: 'v3-sec-4', num: '3', label: '預期效益', done: sec3Done },
        { target: 'v3-sec-5', num: '4', label: '系統、機敏資料與預算', done: getResourceMissingItems().length === 0 }
      ];
    } else if (curId === 'ocr') {
      const o = S.ocr || {};
      const totOcr = totalUserFte();
      const apiOk = o.apiCostStatus !== 'amount' || isFiniteNonNeg(o.apiCostAmount, MAX_API_COST);
      const fteCostStr = String(o.ocrAnnualFteCost ?? '').trim();
      const fteCostOk = fteCostStr === '' || isFinitePositive(fteCostStr, MAX_FTE_UNIT_COST);
      const priorFteStr = String(o.previousFte ?? '').trim();
      const priorFteOk = priorFteStr === '' || isFiniteNonNeg(priorFteStr, MAX_PRIOR_FTE);
      const docsSecDone = o.isExpansion === '是'
        ? Boolean(String(o.previousCaseNo || '').trim()) &&
          (o.expansionMode !== 'cross_unit' || Boolean(String(o.sourceOwnerUnit || '').trim())) &&
          priorFteOk &&
          expansionDocsComplete(o.previousDocuments, 'previous') &&
          (o.newDocuments || []).every(d => ocrDocCompletionInfo(d).isComplete)
        : (o.docs || []).length > 0 &&
          (o.docs || []).some(docPass) &&
          (o.docs || []).every(d => ocrDocCompletionInfo(d).isComplete);
      const benefitSecDone = o.isExpansion === '是'
        ? apiOk && (o.hasNewFte === '否' || (o.hasNewFte === '是' && fteCostOk && !userRowsMissing().length && totOcr.validRows > 0 && totOcr.invalidNumericRows === 0))
        : Boolean(o.isExpansion === '否') && apiOk && fteCostOk && !userRowsMissing().length && totOcr.validRows > 0 && totOcr.invalidNumericRows === 0;
      if (o.isExpansion === '是') {
        items = [
          { target: 'v3-ocr-type', num: '1', label: '新案／舊案擴充', done: Boolean(o.isExpansion) },
          { target: 'ocrExpansionFields', num: '2', label: '擴充文件設定', done: docsSecDone },
          { target: 'ocrExpansionFteSection', num: '3', label: '效益與 API 費用', done: benefitSecDone }
        ];
      } else {
        const eOcr = ocrEval();
        const flowDone = eOcr.qualifiedCount > 0 && eOcr.techPassPendingCount === 0;
        items = [
          { target: 'v3-ocr-type', num: '1', label: '新案／舊案擴充', done: Boolean(o.isExpansion) },
          { target: 'v3-ocr-docs', num: '2', label: '文件辨識快篩', done: eOcr.totalCount > 0 && eOcr.incompleteCount === 0 },
          { target: 'v3-ocr-summary-sec', num: '3', label: '快篩結果總結', done: eOcr.qualifiedCount > 0 },
          { target: 'v3-ocr-flows', num: '4', label: '辨識文件輸入與輸出', done: flowDone },
          { target: 'v3-ocr-benefit', num: '5', label: '成本與效益評估', done: benefitSecDone }
        ];
      }
    } else if (curId === 'ocr_verify') {
      const o = S.ocr || {};
      items = [
        { target: 'ocrSampleAckWrap', num: '1', label: '5/30 份樣本規範確認', done: Boolean(o.sampleAck) }
      ];
    } else if (curId === 'km_benefit') {
      const totKm = totalUserFte();
      const usersOk = Boolean(S.form?.allBankStaff) || (S.users.length > 0 && userRowsMissing().length === 0);
      const focusKm = S.form.benefitFocus || 'both';
      const hasHalfFilledKm = focusKm !== 'quality' && (S.benefits || []).some(b => {
        const anyVal = ['task', 'peopleCount', 'frequencyCount', 'frequencyUnit', 'totalVolume', 'currentMinutes', 'futureMinutes', 'currentHours', 'futureHours', 'savingPct']
          .some(k => String(b?.[k] ?? '').trim() !== '');
        return anyVal && !benefitCalc(b);
      });
      const fteCostStrKm = String(S.form.annualFteCost ?? '').trim();
      const fteCostOkKm = fteCostStrKm === '' || isFinitePositive(fteCostStrKm, MAX_FTE_UNIT_COST);
      const benefitOk = (totKm.validRows > 0 || (S.form.benefit || '').trim().length >= 10) && !hasHalfFilledKm && fteCostOkKm;
      items = [
        { target: 'v3-km-docs', num: '1', label: '檢索文件清單', done: kmDocumentsValid() },
        { target: 'v3-km-benefit', num: '2', label: '使用角色與效益', done: usersOk && benefitOk }
      ];
    } else if (curId === 'start') {
      const nameOk = validateProjectNameValue(S.form.projectName).ok;
      const contactOk = Boolean((S.form.division || '').trim() && (S.form.dept || '').trim() && (S.form.section || '').trim() && (S.form.name || '').trim() && (S.form.ext || '').trim());
      const unitOk = S.form.useSameUnit === 'yes' || S.form.useSameUnit === 'all' ||
        (S.form.useSameUnit === 'no' && (S.form.useUnits || []).length > 0 && (S.form.useUnits || []).every(u => (u.division || '').trim() && (u.dept || '').trim() && (u.testerName || '').trim()));
      items = [
        { target: 'v5-start-name', num: '1', label: '專案名稱', done: nameOk },
        { target: 'v5-start-contact', num: '2', label: '提案單位與聯絡資訊', done: contactOk },
        { target: 'v5-start-unit', num: '3', label: '使用單位設定', done: unitOk }
      ];
    }
    if (!items.length) {
      box.hidden = true;
      box.innerHTML = '';
      $('#v3InlineToc')?.remove();
      return;
    }

    box.hidden = false;
    box.innerHTML = `
      <div class="v3-outline-title">本頁填寫區塊</div>` + items.map(it =>
      `<button type="button" class="v3-outline-item ${it.done ? 'is-done' : ''}" data-act="v3-scroll-to" data-target="${it.target}">
        <span class="v3-outline-num">${it.num}</span><span>${it.label}</span><span class="v3-outline-dot ${it.done ? 'is-done' : 'is-pending'}">${it.done ? '✓' : '待補'}</span>
      </button>`
    ).join('');

    $('#v3InlineToc')?.remove();
  }

  function computeV5PageMissing() {
    const curId = current();
    if (!curId || introMode) return null;
    const missing = [];
    if (curId === 'start') {
      const pNameCheck = validateProjectNameValue(S.form.projectName);
      if (!pNameCheck.ok) missing.push({ label: pNameCheck.message, selector: '[data-k="projectName"]' });
      if (!(S.form.division || '').trim()) missing.push({ label: '提案總處／總部', selector: '[data-k="division"]' });
      if (!(S.form.dept || '').trim()) missing.push({ label: '處部', selector: '[data-k="dept"]' });
      if (!(S.form.section || '').trim()) missing.push({ label: '科別', selector: '[data-k="section"]' });
      if (!(S.form.name || '').trim()) missing.push({ label: '聯絡人姓名', selector: '[data-k="name"]' });
      if (!(S.form.ext || '').trim()) missing.push({ label: '電話／分機', selector: '[data-k="ext"]' });
      if (!S.form.useSameUnit) missing.push({ label: '使用單位選項', selector: '#v5-start-unit' });
      else if (S.form.useSameUnit === 'no') {
        const badIdx = (S.form.useUnits || []).findIndex(u => !(u.division || '').trim() || !(u.dept || '').trim() || !(u.testerName || '').trim());
        if (badIdx >= 0) missing.push({ label: `使用單位 #${badIdx + 1}(含驗測人員類別)`, selector: `[data-use-unit="${badIdx}"]` });
      }
      return missing;
    }
    if (curId === 'wwwww') {
      const e = wEval();
      const isMentorExcl = isMentorExclusive();
      const isMentor = hasMentorScenario();
      e.secs.forEach(sec => {
        (sec.missing || []).forEach(m => {
          const isMentorCourseMsg = m.includes('課程') || m.includes('教材');
          let sel = '#v3-sec-2';
          if (sec.key === 'who') sel = '#v3-sec-1';
          else if (sec.key === 'what' && isMentorExcl) {
            sel = isMentorCourseMsg ? '#mentorCourseSection' : '#mentorStageOverview';
          } else if (sec.key === 'what' && isMentor && isMentorCourseMsg) {
            sel = '#mentorCourseSection';
          }
          const skipFlowJump = isMentorExcl || (sec.key === 'what' && isMentor && isMentorCourseMsg);
          missing.push({ label: m, selector: sel, flowSec: skipFlowJump ? '' : sec.key });
        });
      });
      const tot = totalUserFte();
      const stu = isMentor ? mentorStudentBenefit() : null;
      if (stu?.isPartial) {
        missing.push({ label: '學員訓練時數 (A)(B)(C)(D) 須填寫完整有效正數', selector: '#mentorStudentBenefitCard' });
      } else if (!(tot.validRows > 0 || Boolean(stu?.isValid) || (S.form.benefit || '').trim().length >= 10)) {
        missing.push({ label: '預期效益', selector: '#v3-sec-4' });
      }
      getResourceMissingItems().forEach(item => missing.push(item));
      return missing;
    }
    if (curId === 'km_benefit') {
      if (!kmDocumentsValid()) missing.push({ label: '檢索文件清單', selector: '#v3-km-docs' });
      const totKm = totalUserFte();
      if (!(Boolean(S.form?.allBankStaff) || (S.users.length > 0 && userRowsMissing().length === 0))) missing.push({ label: '使用角色與人數', selector: '#v3-km-benefit' });
      const focusKm = S.form.benefitFocus || 'both';
      const hasHalfFilledKm = focusKm !== 'quality' && (S.benefits || []).some(b => {
        const anyVal = ['task', 'peopleCount', 'frequencyCount', 'frequencyUnit', 'totalVolume', 'currentMinutes', 'futureMinutes', 'currentHours', 'futureHours', 'savingPct']
          .some(k => String(b?.[k] ?? '').trim() !== '');
        return anyVal && !benefitCalc(b);
      });
      const fteCostStrKm = String(S.form.annualFteCost ?? '').trim();
      const fteCostBadKm = fteCostStrKm !== '' && !isFinitePositive(fteCostStrKm, MAX_FTE_UNIT_COST);
      if (!(totKm.validRows > 0 || (S.form.benefit || '').trim().length >= 10) || hasHalfFilledKm || fteCostBadKm) {
        missing.push({ label: fteCostBadKm ? '單一人力成本數值' : (hasHalfFilledKm ? '量化效益未填完欄位' : '預期效益'), selector: '#v3-km-benefit' });
      }
      return missing;
    }
    if (curId === 'ocr_verify') {
      const o = S.ocr || {};
      const { missingRequiredDocs, unnamedFields } = getOcrVerifyIssues();
      missingRequiredDocs.forEach(it => {
        missing.push({ label: `「${it.name}」至少填 1 個辨識欄位`, selector: `#ocr-verify-card-${it.kind}-${it.idx}` });
      });
      if (unnamedFields.length > 0) missing.push({ label: '驗測欄位名稱', selector: '.ocr-doc-card' });
      if (!o.sampleAck) missing.push({ label: '5 份／30 份樣本規範確認', selector: '#ocrSampleAckWrap' });
      return missing;
    }
    if (curId === 'ocr') {
      const o = S.ocr || {};
      if (!o.isExpansion) {
        missing.push({ label: '選擇新案或既有案擴充', selector: '#v3-ocr-type' });
        return missing;
      }
      const totOcr = totalUserFte();
      const apiBad = o.apiCostStatus === 'amount' && !isFiniteNonNeg(o.apiCostAmount, MAX_API_COST);
      if (o.isExpansion === '是') {
        if (!String(o.previousCaseNo || '').trim()) missing.push({ label: '案件編號或名稱', selector: '[data-ocr-field="previousCaseNo"]' });
        if (o.expansionMode === 'cross_unit' && !String(o.sourceOwnerUnit || '').trim()) missing.push({ label: '原上線單位名稱', selector: '[data-ocr-field="sourceOwnerUnit"]' });
        const priorFteStr = String(o.previousFte ?? '').trim();
        if (priorFteStr !== '' && !isFiniteNonNeg(priorFteStr, MAX_PRIOR_FTE)) {
          missing.push({ label: '前案效益 FTE 數值', selector: '[data-ocr-field="previousFte"]' });
        }
        if (!expansionDocsComplete(o.previousDocuments, 'previous') || !(o.newDocuments || []).every(d => ocrDocCompletionInfo(d).isComplete)) {
          missing.push({ label: '擴充文件規格', selector: '#ocrExpansionFields' });
        }
        if (!o.hasNewFte) {
          missing.push({ label: '選擇是否新增 FTE', selector: '#ocrExpansionFteSection' });
        } else if (o.hasNewFte === '是' && (userRowsMissing().length > 0 || totOcr.validRows === 0)) {
          missing.push({ label: '新增效益評估', selector: '#ocrExpansionFteSection' });
        }
        if (apiBad) missing.push({ label: '預估 API 串接費用', selector: '#ocrExpansionFteSection' });
        if (!needsOcrVerifyStep() && !o.sampleAck) missing.push({ label: '5 份／30 份樣本規範確認', selector: '#ocrSampleAckWrap' });
      } else {
        const eOcr = ocrEval();
        const docs = o.docs || [];
        const hasBasicMissing = docs.some(d => {
          if (!String(d.name || '').trim() || !d.isOcr) return true;
          if (d.isOcr === '是' && (!isStrictPositiveIntStr(d.volume, MAX_OCR_DOC_VOL) || !d.printed || !d.clear || !d.complexity)) return true;
          return false;
        });
        if (eOcr.totalCount === 0 || eOcr.incompleteCount > 0 || hasBasicMissing) missing.push({ label: '文件辨識快篩規格', selector: '#v3-ocr-docs' });
        const allNonOcr = docs.length > 0 && docs.every(d => d.isOcr === '否');
        if (!allNonOcr) {
          if (eOcr.ocrDocs.length > 0 && eOcr.qualifiedCount === 0) {
            missing.push({ label: '尚無技術符合文件(需改善或改填一般案)', selector: '#v3-ocr-summary-sec' });
          }
          if (eOcr.qualifiedCount > 0 && eOcr.techPassPendingCount > 0) missing.push({ label: '辨識文件輸入與輸出', selector: '#v3-ocr-flows' });
          if (userRowsMissing().length > 0 || totOcr.validRows === 0 || apiBad) {
            missing.push({ label: apiBad ? '預估 API 串接費用' : '成本與效益評估', selector: '#v3-ocr-benefit' });
          }
        }
      }
      return missing;
    }
    return null;
  }

  function updateV5NavStatus() {
    const slot = $('#v5NavStatus');
    if (!slot) return;
    const missing = computeV5PageMissing();
    if (!missing) {
      slot.innerHTML = '';
      slot.hidden = true;
      return;
    }
    slot.hidden = false;
    if (missing.length === 0) {
      slot.innerHTML = `<span class="v5-nav-text-status is-ok">✓ 本頁已填妥</span>`;
    } else {
      const first = missing[0];
      slot.innerHTML = `<span class="v5-nav-text-status is-warn">尚缺 <strong>${missing.length}</strong> 項必填(${esc(first.label)})</span><button type="button" class="v5-nav-jump-link" data-act="v5-jump-missing" data-selector="${esc(first.selector || '')}" data-flow-sec="${esc(first.flowSec || '')}" title="點擊直接前往第一個待補欄位">帶我去填 →</button>`;
    }
  }

  // 在表單內打字或切換選單時即時更新左側子區塊與頁尾缺漏導航條
  let _outlineTimer = null;
  function scheduleSidebarOutlineRefresh() {
    clearTimeout(_outlineTimer);
    _outlineTimer = setTimeout(() => {
      const id = current();
      if (id && N[id]) {
        renderSidebarOutline(N[id]);
        updateV5NavStatus();
      }
    }, 80);
  }
  document.addEventListener('input', (e) => {
    if (e.target && e.target.closest('#view')) scheduleSidebarOutlineRefresh();
  });
  document.addEventListener('change', (e) => {
    if (e.target && e.target.closest('#view')) scheduleSidebarOutlineRefresh();
  });

  const FORM_REQ_NOTE_PAGES = new Set(['wwwww', 'km_benefit', 'ocr', 'ocr_verify', 'meta_info', 'start']);
  const V5_PAGE_SCOPE_HINTS = {
    ocr: '主要填寫項目：辨識文件規格、每月文件數量、辨識文件輸入與輸出，及預期效益',
    ocr_verify: '主要填寫項目：辨識欄位清單與範例示意，及 5/30 份樣本規範確認',
    km1: '主要填寫項目：使用對象、文件類型與查詢入口',
    km_benefit: '主要填寫項目：檢索文件清單、使用角色人數與預期效益',
    wwwww: '主要填寫項目：使用角色、現行作業流程與 AI 協助環節、預期效益，及系統／機敏資料(含個資)／預算評估',
    meta_info: '主要填寫項目：系統串接、機敏資料(含個資)與專案預算評估',
    start: '主要填寫項目：專案名稱、提案單位與聯絡窗口、使用單位'
  };
  function head(node, eyebrow) {
    const curId = current();
    const showReqNote = FORM_REQ_NOTE_PAGES.has(curId);
    const scopeHint = V5_PAGE_SCOPE_HINTS[curId] || '';
    const stageName = F.stages[node.stage] || F.stages[F.stages.length - 1] || '';
    const combinedNote = scopeHint
      ? `${scopeHint}${showReqNote ? '。(除標示「選填」外皆為必填)' : ''}`
      : (showReqNote ? '除標示「選填」外，其餘欄位皆為必填。' : '');
    return `<div class="eyebrow">${esc(eyebrow || ('STEP ' + visibleStep(node) + '｜' + stageName))}</div>
      <h2 class="view-title">${esc(node.title)}</h2>
      ${combinedNote ? `<p class="v5-scope-line">${esc(combinedNote)}</p>` : ''}
      ${node.desc ? `<p class="view-desc">${esc(node.desc)}</p>` : ''}`;
  }
  const pendingTag = (p) => p ? `<span class="tag tag-pending">${esc(p)}</span>` : '';
  const navBar = (nextLabel, opts = {}) => {
    const o = typeof opts === 'string' ? { backLabel: opts } : (opts || {});
    return `<div class="nav">
      <div class="nav-left-group">
        <button class="btn btn-ghost" data-act="back" type="button">${esc(o.backLabel || '← 上一步')}</button>
      </div>
      <div class="v5-nav-right-group">
        <div class="v5-nav-status" id="v5NavStatus" aria-live="polite" hidden></div>
        ${nextLabel ? `<button class="btn btn-primary" data-act="next" type="button" ${o.disabled ? 'disabled' : ''}>${esc(nextLabel)}</button>` : (o.right || '<span></span>')}
      </div>
      ${o.missingGate ? '<div id="wGate" class="nav-gate" role="alert" hidden></div>' : ''}
    </div>`;
  };

  /* ================= 首頁、分流、KM2.0 與共用表單畫面（已抽離至 js/view_forms.js） ================= */
  const {
    viewIntro, viewKmEval, checkProjectNameDuplicate, renderProjectNameDupHtml, viewStart, viewForm, metaInfoInnerHtml, userInterfaceFoldHtml, viewMetaInfo, systemSummaryText, piiSummaryText, validateResourceRows, validateFields, openMailtoDraft, downloadTextFile, copyTextToClipboard, postIntegrationWebhook, referralContactKey, buildNonAiReferralText, buildOutcomeReferralText, openFeedbackModal, viewChoice, viewScenarioChoice, viewMultiChoice, usersHtml, dataSourcesHtml, dataSourcesStatus, dataSourcesSummaryText, benefitHtml
  } = window.FAPGT_MODS.createViewForms({
    F, N, $, $$, esc, fmtN, getState: () => S, getIntroMode: () => introMode,
    openDetailsSet, current, go, back,
    head, pendingTag, navBar, trail: () => trail(), fmtTime, toast,
    benefitPeriods, overallPeriods, MAX_FTE_UNIT_COST, isFinitePositive,
    benefitCalc, totalUserFte, totalExternalSystemCost, monthlyCasesState, totalMonthlyCases,
    fteStatusInfo, renderOcrApiCostBoxHtml: () => renderOcrApiCostBoxHtml(),
    loadLastContact: () => loadLastContact(),
    isSysNeededValue, isSysNoneValue, isPiiYesValue, isPiiNoValue,
    hasMentorScenario, isMentorExclusive, mentorStudentBenefit, mentorEval, MENTOR_MATERIAL_OPTIONS
  });

  /* ================= OCR Excel 批次匯入（按需載入 js/jszip.min.js + js/ocr_excel_import.js） ================= */
  let _ocrExcelMod = null;
  async function ensureOcrExcelMod() {
    if (_ocrExcelMod) return _ocrExcelMod;
    const loads = [];
    if (typeof window.JSZip !== 'function') loads.push(loadScriptOnce('js/jszip.min.js', false));
    if (!window.FAPGT_MODS?.createOcrExcelImport) loads.push(loadScriptOnce('js/ocr_excel_import.js', true));
    if (loads.length) await Promise.all(loads);
    _ocrExcelMod = window.FAPGT_MODS.createOcrExcelImport({
      N, $, $$, esc, fmtN,
      blankOcrField, normalizeOcrField, blankDoc, normalizeDoc,
      blankExpansionField, blankExpansionDoc, normalizeExpansionDoc,
      getState: () => S, save, MAX_OCR_DOC_VOL, MAX_OCR_PAGES, isStrictPositiveIntStr, render, toast
    });
    return _ocrExcelMod;
  }
  async function handleOcrExcelFile(file) {
    try {
      const mod = await ensureOcrExcelMod();
      return await mod.handleOcrExcelFile(file);
    } catch (err) {
      toast(err?.message || 'Excel 匯入元件載入失敗，請重新整理後再試');
    }
  }
  function clearPendingOcrExcelData() {
    _ocrExcelMod?.clearPendingOcrExcelData?.();
  }

  /* ================= OCR 畫面渲染（已抽離至 js/view_ocr.js） ================= */
  const {
    renderOcrApiCostBoxHtml, expansionDocsComplete, expansionDocsText, ocrExpansionFteText, updateOcrGuidedStepDom, needsOcrVerifyStep, viewOcr, viewOcrVerify, updateOcrStatus
  } = window.FAPGT_MODS.createViewOcr({
    N, $, $$, esc, fmtN, getState: () => S, getWEntering: () => wEntering, openDetailsSet, current, renderSidebarOutline,
    head, navBar, usersHtml, benefitHtml, userInterfaceFoldHtml, hasMentorScenario,
    MAX_OCR_DOC_VOL, isStrictPositiveIntStr, totalUserFte,
    ocrDocUnitCost, totalOcrCost, docPass, ocrDocCategory, ocrDocCompletionInfo, ocrEval
  });

  /* ================= 一般需求與 KM 效益畫面（已抽離至 js/view_workflow.js） ================= */
  const {
    viewKmBenefit, availableRolePillsHtml, updateWorkflowDiagramPreview, openFlowStepEditor, setUserCountSafe, setStepCountSafe, importWorkflowToBenefits, doImportWorkflowToBenefits, viewW, updateW,
    collectFlatEditableSteps, updateFlowRightPanel, updateFlowEditModal, updateFlowQuickSetupBar
  } = window.FAPGT_MODS.createViewWorkflow({
    F, $, $$, esc, fmtN, getState: () => S, getWEntering: () => wEntering,
    blankUser, blankWorkflowStep,
    isBranchEnabled, getBranchOwner, computeWorkflowPainMap, flattenWorkflowSteps, formatWorkflowSummaryText, syncWorkflowToState,
    save, render, head, navBar, metaInfoInnerHtml, usersHtml, dataSourcesHtml, benefitHtml, toast,
    totalUserFte, userRowsMissing, selectedKmSources, kmSourceLabel, isValidExternalUrl, kmDocumentsValid, wEval, lampText,
    hasMentorScenario, isMentorExclusive, mentorStudentBenefit, mentorEval, MENTOR_MATERIAL_OPTIONS,
    isSysNeededValue, isPiiYesValue
  });

  /* ================= 結果頁與摘要畫面（已抽離至 js/view_outcome.js） ================= */
  const {
    trail, resultRows, viewOutcome, wTableHtml
  } = window.FAPGT_MODS.createViewOutcome({
    F, N, esc, nl2br, fmtN, getState: () => S, formatWorkflowSummaryText, go, back, derived, visibleStep,
    head, pendingTag, systemSummaryText, piiSummaryText, dataSourcesSummaryText,
    totalUserFte, ocrDocUnitCost, totalOcrCost, ocrCostCoverageText,
    totalExternalSystemCost, ocrApiCostSummaryText, ocrDocSystemSummary,
    fteImpactText, docPass, ocrEval, selectedKmSourceLabels, kmDocumentsText,
    situationsSummaryText, wEval, expansionDocsText, ocrExpansionFteText,
    isSysNeededValue, isSysNoneValue, isPiiYesValue, isPiiNoValue,
    hasMentorScenario, isMentorExclusive, mentorStudentBenefit, mentorEval, MENTOR_MATERIAL_OPTIONS, overallPeriods
  });

  /* ---------- 側欄（v2.1 改為單欄聚焦，不再顯示常駐右側欄） ---------- */
  function renderSide() {
    const side = $('#side');
    if (side) side.innerHTML = '';
  }

  function updatePanels() {
    if (window.FAPGT_LIVE_PANEL && typeof window.FAPGT_LIVE_PANEL.updatePanels === 'function') {
      window.FAPGT_LIVE_PANEL.updatePanels();
    } else {
      document.dispatchEvent(new CustomEvent('fapgt:refresh-panels'));
    }
  }

  function updateMentorCalcBars(root) {
    const scope = root || $('#view') || document;
    const stu = mentorStudentBenefit(S);
    const tot = totalUserFte(S);
    const calcBar = $('#mentorStudentCalcBar', scope);
    if (calcBar) {
      if (stu.isValid) {
        calcBar.innerHTML = `<span>✓ 學員訓練提升：年約 <b>${fmtN(stu.yearlyHours, 1)} 小時</b>（<b>${fmtN(stu.fte, 2)} FTE</b>，公式：A×B×C×D÷60÷${F.meta.fteBase}）</span>`;
        calcBar.classList.remove('is-warn');
        calcBar.classList.add('is-ok');
      } else if (stu.isPartial) {
        calcBar.innerHTML = '<span style="color:#b45309">⚠ 請完整填寫 (A)(B)(C)(D) 四項正數以試算學員訓練 FTE</span>';
        calcBar.classList.remove('is-ok');
        calcBar.classList.add('is-warn');
      } else {
        calcBar.innerHTML = '<span>填寫 (A)(B)(C)(D) 四項參數後自動換算學員訓練提升 FTE</span>';
        calcBar.classList.remove('is-ok', 'is-warn');
      }
    }
    const combinedBar = $('#mentorCombinedTotalBar', scope);
    if (combinedBar) {
      const instFte = tot.validRows ? tot.totalFte : 0;
      const instYearly = tot.validRows ? tot.totalYearly : 0;
      const stuFte = stu.isValid ? stu.fte : 0;
      const stuYearly = stu.isValid ? stu.yearlyHours : 0;
      const sumFte = instFte + stuFte;
      const sumYearly = instYearly + stuYearly;
      combinedBar.innerHTML = `<span>雙面向合計總效益：面向一講師 <strong>${fmtN(instFte, 2)} FTE</strong> ＋ 面向二學員 <strong>${fmtN(stuFte, 2)} FTE</strong> ＝ <strong>${fmtN(sumFte, 2)} FTE</strong>（年合計約 ${fmtN(sumYearly, 1)} 小時）</span>`;
    }
  }

  /* ================= 事件綁定 ================= */
  function bind(id, node) {
    const view = $('#view');

    if (!view._v5MentorAndStaffBound) {
      view._v5MentorAndStaffBound = true;
      view.addEventListener('change', (e) => {
        const staffChk = e.target.closest('[data-act="toggle-all-bank-staff"]');
        if (staffChk) {
          S.form.allBankStaff = Boolean(staffChk.checked);
          save();
          render();
          return;
        }
        const mMat = e.target.closest('[data-mentor-mat]');
        if (mMat) {
          S.mentor = Object.assign(blankMentor(), S.mentor || {});
          const opt = mMat.dataset.mentorMat;
          const set = new Set(Array.isArray(S.mentor.materialTypes) ? S.mentor.materialTypes : []);
          if (mMat.checked) set.add(opt);
          else set.delete(opt);
          S.mentor.materialTypes = Array.from(set);
          const matChip = mMat.closest('.mentor-mat-chip, .v5-seg-opt, .multi-opt, label');
          if (matChip) {
            matChip.classList.toggle('is-checked', mMat.checked);
            matChip.classList.toggle('is-active', mMat.checked);
          }
          if (opt === '其他') {
            const otherInp = $('[data-mentor-field="materialOther"]', view);
            const otherWrap = $('#mentorMaterialOtherWrap', view)
              || $('[data-mentor-other-wrap]', view)
              || otherInp?.closest('.field, .u-field, .mentor-other-wrap');
            if (otherWrap) otherWrap.hidden = !mMat.checked;
            if (otherInp) {
              if (!otherWrap) otherInp.hidden = !mMat.checked;
              if (mMat.checked) otherInp.focus?.();
            }
          }
          save();
          updatePanels();
          if (current() === 'wwwww') updateW();
        }
      });
      view.addEventListener('input', (e) => {
        const mField = e.target.closest('[data-mentor-field]');
        if (mField) {
          S.mentor = Object.assign(blankMentor(), S.mentor || {});
          const key = mField.dataset.mentorField;
          S.mentor[key] = mField.value;
          mField.classList.remove('invalid');
          mField.removeAttribute('aria-invalid');
          save();
          updatePanels();
          if (current() === 'wwwww') updateW();
          return;
        }
        const mBen = e.target.closest('[data-mentor-benefit]');
        if (mBen) {
          S.mentor = Object.assign(blankMentor(), S.mentor || {});
          const key = mBen.dataset.mentorBenefit;
          S.mentor[key] = mBen.value;
          mBen.classList.remove('invalid');
          mBen.removeAttribute('aria-invalid');
          save();
          updateMentorCalcBars(view);
          updatePanels();
          if (current() === 'wwwww') updateW();
        }
      });
    }

    // 保留 <details> 展開狀態，避免點選選項重繪時突然收合
    $$('details[data-keep-open]', view).forEach(det => {
      det.addEventListener('toggle', () => {
        const key = det.dataset.keepOpen;
        if (!key) return;
        if (det.open) openDetailsSet.add(key);
        else openDetailsSet.delete(key);
      });
    });

    // 點擊缺漏項目快速導航定位
    view.addEventListener('click', (e) => {
      const link = e.target.closest('.gate-missing-link');
      if (link) {
        e.preventDefault();
        const secKey = link.dataset.scrollSec;
        if (current() === 'wwwww' && !isMentorExclusive() && (S._wLayoutMode || 'flow') === 'flow' && ['who', 'what', 'when', 'where', 'thing'].includes(secKey)) {
          if (typeof window._fapgtJumpFlowMissing === 'function') {
            window._fapgtJumpFlowMissing(secKey);
            return;
          }
        }
        let targetEl = null;
        if (secKey === 'who') targetEl = $('#v3-sec-1') || document.querySelector('[data-workflow-stage="1"]');
        else if (secKey === 'what' || secKey === 'when') targetEl = (isMentorExclusive() ? ($('#mentorStageOverview') || $('#mentorCourseSection')) : document.querySelector('.workflow-step-list')) || $('#v3-sec-2');
        else if (secKey === 'where') targetEl = document.querySelector('[data-field="dataSources"]') || $('#v3-sec-2');
        else if (secKey === 'thing') targetEl = document.querySelector('[data-k="output"]') || $('#v3-sec-2');

        if (targetEl) {
          ensureWorkflowStageExpanded(targetEl);
          targetEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
          const focusInput = targetEl.querySelector('input:not([type=hidden]):not([disabled]), textarea:not([disabled])');
          if (focusInput) {
            focusInput.focus();
            focusInput.classList.add('flash-attention');
            setTimeout(() => focusInput.classList.remove('flash-attention'), 1500);
          }
        }
      }
    });

    // 通用 data-k 綁定
    $$('[data-k]', view).forEach(el => {
      const evt = el.type === 'radio' ? 'change' : 'input';
      el.addEventListener(evt, () => {
        S.form[el.dataset.k] = el.value; save();
        if (['division', 'dept', 'section', 'name', 'ext'].includes(el.dataset.k)) saveLastContactFromForm();
        const f = el.closest('.field');
        if (f && f.classList.contains('invalid')) { f.classList.remove('invalid'); const er = $('.err', f); er && er.remove(); }
        if (el.dataset.k === 'projectName') updateProjectNameCounter();
        if (el.dataset.k === 'email') updateEmailDomainSuggestions(el.value);
        if (el.dataset.k === 'annualFteCost' || el.dataset.k === 'actualMonthlyCases') updateFteSummaryCard(el.closest('.benefit-section') || view);
        if (el.dataset.w || (id === 'wwwww' && el.dataset.k === 'benefit')) updateW();
        if ((id === 'meta_info' || id === 'wwwww') && (el.dataset.k === 'hasSys' || el.dataset.k === 'hasPII' || el.dataset.k === 'hasBudget')) {
          const secName = el.dataset.k === 'hasSys' ? 'system' : (el.dataset.k === 'hasPII' ? 'pii' : 'budget');
          const section = $(`[data-resource-section="${secName}"]`, view);
          if (section) section.hidden = el.dataset.k === 'hasSys'
            ? !isSysNeededValue(el.value)
            : (el.dataset.k === 'hasPII' ? !isPiiYesValue(el.value) : el.value !== '有預算');
          if (id === 'wwwww') updateW();
        }
      });
    });

    if (id === 'meta_info' || id === 'wwwww') {
      $$('[data-resource][data-key]', view).forEach(el => el.addEventListener((el.tagName === 'SELECT' || el.type === 'radio') ? 'change' : 'input', () => {
        if (el.type === 'radio') {
          el.closest('.v5-seg-group')?.querySelectorAll('.v5-seg-opt').forEach(lb => lb.classList.remove('is-active'));
          el.closest('.v5-seg-opt')?.classList.add('is-active');
        }
        const rows = el.dataset.resource === 'system' ? S.systems : S.piiItems;
        const idx = +el.dataset.index;
        const row = rows[idx];
        if (row) {
          row[el.dataset.key] = el.value;
          el.classList.remove('invalid');
          if (el.dataset.resource === 'system' && el.dataset.key === 'devType') {
            const costWrap = $(`[data-sys-cost-wrap="${idx}"]`, view);
            if (costWrap) costWrap.hidden = el.value !== '外部廠商開發';
            if (el.value !== '外部廠商開發') row.devCost = '';
            const vendorInp = $(`[data-resource="system"][data-index="${idx}"][data-key="vendor"]`, view);
            if (vendorInp) {
              if (el.value === '尚待確認') vendorInp.classList.remove('invalid');
              const vendorReqEl = $(`[data-sys-vendor-req="${idx}"]`, view);
              if (vendorReqEl) {
                vendorReqEl.innerHTML = el.value === '尚待確認'
                  ? ' <span class="badge-opt">選填</span>'
                  : '<span class="req">*</span>';
              } else {
                const vendorLbl = vendorInp.closest('.benefit-field')?.querySelector('label');
                if (vendorLbl) {
                  vendorLbl.innerHTML = el.value === '尚待確認'
                    ? '廠商名稱或 IT 窗口 <span class="badge-opt">選填</span>'
                    : '廠商名稱或 IT 窗口<span class="req">*</span>';
                }
              }
            }
          }
          save();
          if (el.dataset.resource === 'system' && (el.dataset.key === 'devType' || el.dataset.key === 'devCost')) {
            const extTotal = totalExternalSystemCost();
            const sumEl = $('#sysExtCostSummary', view);
            if (sumEl) {
              sumEl.hidden = !(extTotal > 0);
              sumEl.innerHTML = `外部廠商開發費用合計：<strong>$${fmtN(Math.round(extTotal), 0)} 元</strong>(將自動計入效益說明與簡報)`;
            }
          }
        }
      }));
    }
    if (id === 'wwwww') {
      $$('[data-source-row][data-source-key]', view).forEach(el => el.addEventListener('input', () => {
        const row = S.dataSources[+el.dataset.sourceRow];
        if (row) { row[el.dataset.sourceKey] = el.value; save(); updateW(); }
      }));
      $$('[data-step-idx][data-step-field]', view).forEach(el => {
        const evt = el.type === 'checkbox' ? 'change' : 'input';
        el.addEventListener(evt, () => {
          const step = S.workflowSteps[+el.dataset.stepIdx];
          if (step) {
            step[el.dataset.stepField] = el.type === 'checkbox' ? el.checked : el.value;
            syncWorkflowToState();
            save();
            updateW();
            updateWorkflowDiagramPreview();
          }
        });
      });
    }

    // 專案命名 Chips 點擊
    $$('[data-chip]', view).forEach(el => el.addEventListener('click', () => {
      S.form.projectName = el.dataset.chip;
      const input = $('[data-k="projectName"]', view);
      if (input) input.value = S.form.projectName;
      updateProjectNameCounter();
      save();
      toast('已套用專案名稱範例');
    }));

    // 使用單位單選切換
    $$('input[name="useSameUnit"]', view).forEach(el => el.addEventListener('change', () => {
      el.closest('.v5-seg-group')?.querySelectorAll('.v5-seg-opt').forEach(lb => lb.classList.remove('is-active'));
      el.closest('.v5-seg-opt')?.classList.add('is-active');
      S.form.useSameUnit = el.value;
      const uWrap = $('[data-field="useSameUnit"]', view);
      if (uWrap) { uWrap.classList.remove('invalid'); $('.err', uWrap)?.remove(); }
      const box = $('#diffUnitBox');
      if (box) box.hidden = el.value !== 'no';
      save();
    }));

    // 跨單位提案使用單位欄位綁定
    if (id === 'start') {
      $$('[data-use-unit][data-uuk]', view).forEach(el => el.addEventListener('input', () => {
        const idx = +el.dataset.useUnit;
        const key = el.dataset.uuk;
        if (S.form.useUnits && S.form.useUnits[idx]) {
          S.form.useUnits[idx][key] = el.value;
          el.classList.remove('invalid');
          el.removeAttribute('aria-invalid');
          el.closest('.field')?.querySelector('.err')?.remove();
          if (idx === 0) {
            if (key === 'division') S.form.useDivision = el.value;
            if (key === 'dept') S.form.useDept = el.value;
            if (key === 'testerName') S.form.useTesterName = el.value;
          }
          save();
          el.classList.remove('invalid');
          el.removeAttribute('aria-invalid');
        }
      }));
    }

    // [P2-1] AI 場景卡片點擊與鍵盤（Enter / Space）操作
    if (id === 'scenario') {
      const toggleScenarioOpt = (optId, restoreFocus = false) => {
        let selected = Array.isArray(S.choices.scenario)
          ? [...S.choices.scenario]
          : (S.choices.scenario ? [S.choices.scenario] : []);

        let nextSelected;
        if (optId === 'unknown') {
          if (selected.includes('unknown')) nextSelected = [];
          else nextSelected = ['unknown'];
        } else {
          nextSelected = selected.filter(x => x !== 'unknown');
          const idx = nextSelected.indexOf(optId);
          if (idx >= 0) nextSelected.splice(idx, 1);
          else nextSelected.push(optId);
        }

        S.choices.scenario = nextSelected;
        save();
        render(false);
        if (restoreFocus) {
          $(`[data-scenario-opt="${optId}"]`, $('#view'))?.focus?.();
        }
      };
      $$('[data-scenario-opt]', view).forEach(card => {
        card.addEventListener('click', (e) => {
          if (e.target.closest('.scenario-more-details')) return;
          toggleScenarioOpt(card.dataset.scenarioOpt, false);
        });
        card.addEventListener('keydown', (e) => {
          if (e.target.closest('.scenario-more-details')) return;
          if (e.key === 'Enter' || e.key === ' ' || e.key === 'Spacebar') {
            e.preventDefault();
            toggleScenarioOpt(card.dataset.scenarioOpt, true);
          }
        });
      });
    }

    // 單選題點擊
    $$('[data-opt]', view).forEach(el => el.addEventListener('click', () => {
      const opt = node.options.find(o => o.id === el.dataset.opt);
      const prevScenarioKey = formatScenarioKey(S._activeScenarioKey || S.choices.scenario);
      const changedScenario = id === 'scenario' && prevScenarioKey && prevScenarioKey !== opt.id;
      if (changedScenario) {
        clearPreviousScenario(prevScenarioKey);
        const restored = restoreScenarioDraft(opt.id);
        S.choices[id] = opt.id;
        S._activeScenarioKey = opt.id;
        go(opt.next);
        if (restored) toast('已切換 AI 場景，並已為您完整還原先前填寫內容！');
        else toast('已切換 AI 場景，先前內容已安全暫存，基本資料已保留');
      } else {
        S.choices[id] = opt.id;
        if (id === 'scenario') S._activeScenarioKey = opt.id;
        go(opt.next);
      }
    }));

    // 複選題：儲存所有勾選項，由「下一步」統一判斷去向
    $$('[data-multi-opt]', view).forEach(el => el.addEventListener('change', () => {
      const selected = new Set(Array.isArray(S.choices[id]) ? S.choices[id] : []);
      if (el.checked) selected.add(el.dataset.multiOpt);
      else selected.delete(el.dataset.multiOpt);
      S.choices[id] = Array.from(selected);
      el.closest('.multi-opt')?.classList.toggle('selected', el.checked);
      if (id === 'km_sources' && el.dataset.multiOpt === 'other') {
        const field = $('#kmOtherSourceField', view);
        if (field) field.hidden = !el.checked;
        if (el.checked) $('#kmOtherSource', view)?.focus();
      }
      save();
    }));
    $('#kmOtherSource', view)?.addEventListener('input', el => {
      S.form.kmOtherSource = el.target.value;
      save();
    });

    // 知識檢索文件清單：來源選項僅來自前一步勾選結果。
    $$('[data-km-doc][data-km-doc-key]', view).forEach(el => {
      el.addEventListener(el.tagName === 'SELECT' ? 'change' : 'input', () => {
        const idx = +el.dataset.kmDoc;
        const row = S.kmDocuments[idx];
        if (!row) return;
        const sourceChanged = el.dataset.kmDocKey === 'source' && row.source !== el.value;
        row[el.dataset.kmDocKey] = el.value;
        el.classList.remove('invalid');
        if (sourceChanged) {
          if (el.value !== 'dept_private') {
            row.owner = ''; row.audience = ''; row.frequency = '';
          }
          save();
          render();
          return;
        }
        const card = el.closest('.km-doc-card');
        if (card) {
          const priv = row.source === 'dept_private';
          const isWeb = row.source === 'external_web';
          const rawCnt = String(row.count ?? '').trim();
          const countOk = isWeb
            ? (!rawCnt || (Number.isInteger(Number(rawCnt)) && Number(rawCnt) > 0))
            : (Number.isInteger(Number(rawCnt)) && Number(rawCnt) > 0);
          const rawLoc = String(row.location || '').trim();
          const locOk = isWeb ? isValidExternalUrl(rawLoc) : Boolean(rawLoc);
          const urlErr = isWeb && Boolean(rawLoc) && !locOk;
          const locInput = card.querySelector(`[data-km-doc="${idx}"][data-km-doc-key="location"]`);
          const errEl = card.querySelector(`[data-km-url-err="${idx}"]`);
          if (locInput && isWeb) locInput.classList.toggle('invalid', urlErr);
          if (errEl) errEl.hidden = !urlErr;
          const ok = Boolean((row.name || '').trim() && (row.source || '').trim() && locOk && countOk)
            && (!priv || Boolean((row.owner || '').trim() && (row.audience || '').trim() && (row.frequency || '').trim()));
          card.classList.toggle('is-done', ok);
          const numEl = card.querySelector('.ocr-gs-num');
          if (numEl) numEl.textContent = ok ? '✓' : `${idx + 1}`;
          const stEl = card.querySelector('.u-hint-tag, .ocr-gs-status');
          if (stEl) {
            stEl.textContent = ok ? '✓ 已填妥' : '填寫中';
            stEl.classList.toggle('is-ok', ok);
          }
        }
        save();
      });
    });

    $$('[data-situation][data-situation-key]', view).forEach(el => el.addEventListener('input', () => {
      const row = S.situations[+el.dataset.situation];
      if (!row) return;
      row[el.dataset.situationKey] = el.value;
      el.classList.remove('invalid');
      save();
      updateW();
    }));
    $$('[data-attachment-title]', view).forEach(el => el.addEventListener('input', () => {
      const item = S.attachments.find(entry => entry.id === el.dataset.attachmentTitle);
      if (!item) return;
      item.title = el.value;
      const description = el.closest('.attachment-item')?.querySelector('.attachment-item > .help');
      if (description) description.textContent = `每張圖片會各新增一頁「附件－${item.title.trim() || '項目名稱'}」簡報。`;
      save();
    }));
    $$('[data-attachment-upload]', view).forEach(el => el.addEventListener('change', async () => {
      const files = Array.from(el.files || []);
      el.value = '';
      await addAttachmentImages(el.dataset.attachmentUpload, files);
    }));

    // KM2.0 專用型資料明細
    // 多使用者表格事件

    $$('[data-v3-count]', view).forEach(el => el.addEventListener('change', () => {
      const kind = el.dataset.v3Count;
      const val = parseInt(el.value, 10);
      if (!Number.isFinite(val) || val < 1) { el.value = kind === 'users' ? S.users.length : S.workflowSteps.length; return; }
      if (kind === 'users') setUserCountSafe(Math.min(15, val));
      else if (kind === 'steps') setStepCountSafe(Math.min(12, val));
    }));
    bindUsers(view);
    bindBenefits(view);
    // textarea 自動長高已統一由 syncAutoGrowTextareas 委派與批次處理

    // OCR 專用綁定（含 P3-OCR 與 P3-OCR-2）
    if (node && (node.type === 'ocr' || node.type === 'ocr_verify')) bindOcr();

    // 人事時地物專用更新
    if (node && node.type === 'wwwww') updateW();

    // 共同按鈕綁定
    bindActs(view, id, node);
  }

  function updateEmailDomainSuggestions(val) {
    const datalist = $('#emailDomainList');
    if (!datalist) return;
    const domain = '@fubon.com';
    const clean = String(val || '').trim();
    if (!clean) {
      datalist.innerHTML = `<option value="${domain}">富邦行內網域 (${domain})</option>`;
      return;
    }
    const atIdx = clean.indexOf('@');
    const prefix = atIdx >= 0 ? clean.slice(0, atIdx) : clean;
    if (prefix) {
      const safePrefix = esc(prefix);
      datalist.innerHTML = `
        <option value="${safePrefix}${domain}">富邦行內信箱 (${safePrefix}${domain})</option>
        <option value="${domain}">富邦行內網域 (${domain})</option>
      `;
    } else {
      datalist.innerHTML = `<option value="${domain}">富邦行內網域 (${domain})</option>`;
    }
  }

  function updateProjectNameCounter() {
    const pName = S.form.projectName || '';
    const counter = $('#pNameCounter');
    if (counter) {
      const len = pName.trim().length;
      counter.className = 'char-counter' + ((len > 15 || len === 1) ? ' over' : (len >= 13 ? ' warn' : ''));
      const suffix = len > 15 ? '(超過 15 字將無法繼續)' : (len === 1 ? '(至少需 2 個字)' : '');
      counter.textContent = `${pName.length} / 15 字${suffix}`;
    }
    const dupEl = $('#pNameDupCheck');
    if (dupEl) dupEl.innerHTML = renderProjectNameDupHtml(pName);
  }

  function bindUsers(root) {
    $$('[data-u]', root).forEach(el => {
      el.addEventListener('input', () => {
        const u = S.users[+el.dataset.u];
        if (u) {
          u[el.dataset.uk] = el.value;
          el.classList.remove('invalid');
          el.removeAttribute('aria-invalid');
          const roleCard = el.closest('.u-role-card');
          if (roleCard) {
            const roleDone = Boolean(String(u.unit || '').trim() && String(u.role || '').trim() && Number(u.count) > 0);
            roleCard.classList.toggle('is-done', roleDone);
            const rNumEl = roleCard.querySelector('.ocr-gs-num');
            if (rNumEl) {
              rNumEl.classList.toggle('is-done', roleDone);
              rNumEl.textContent = roleDone ? '✓' : `${+el.dataset.u + 1}`;
            }
          }
          save();
          if (current() === 'wwwww') {
            updateW();
            if (el.dataset.uk === 'role') {
              $$('.workflow-step-card', root).forEach(card => {
                const sIdx = +card.dataset.stepCardIdx;
                const selector = $('.workflow-role-selector', card);
                if (selector && S.workflowSteps[sIdx]) {
                  const customInput = $('.workflow-role-custom-input', selector);
                  const customVal = customInput ? customInput.value : '';
                  selector.innerHTML = availableRolePillsHtml(S.workflowSteps[sIdx], sIdx) +
                    `<input type="text" class="workflow-role-custom-input" data-step-idx="${sIdx}" data-step-field="roleCustom" value="${esc(customVal)}" placeholder="手動補充其他人員／協辦角色(例：外部廠商、跨部門經辦)">`;
                  $$('[data-act="toggle-step-role"]', selector).forEach(pill => pill.addEventListener('click', (ev) => {
                    ev.preventDefault();
                    const role = pill.dataset.role;
                    const st = S.workflowSteps[sIdx];
                    if (!Array.isArray(st.roles)) st.roles = [];
                    const rIdx = st.roles.indexOf(role);
                    if (rIdx >= 0) st.roles.splice(rIdx, 1);
                    else st.roles.push(role);
                    syncWorkflowToState(); save(); render();
                  }));
                  $('[data-step-field="roleCustom"]', selector)?.addEventListener('input', (ev) => {
                    S.workflowSteps[sIdx].roleCustom = ev.target.value;
                    syncWorkflowToState(); save(); updateW(); updateWorkflowDiagramPreview();
                  });
                }
              });
            }
          }
        }
      });
    });

    $$('[data-deluser]', root).forEach(el => el.addEventListener('click', () => {
      const idx = +el.dataset.deluser;
      const u = S.users[idx];
      if (!u) return;
      const snap = JSON.parse(JSON.stringify(S.users));
      const label = u.role ? `角色「${u.role}」` : `角色 ${idx + 1}`;
      S.users.splice(idx, 1);
      save();
      render();
      showUndoToast(`已移除${label}`, () => {
        S.users = snap;
        save(); render();
      });
    }));
  }

  function bindBenefits(root) {
    $$('[data-b]', root).forEach(el => el.addEventListener(el.tagName === 'SELECT' ? 'change' : 'input', () => {
      const b = S.benefits[+el.dataset.b];
      if (!b) return;
      b[el.dataset.bk] = el.value;
      el.classList.remove('invalid');
      if (el.dataset.bk === 'calcMode') { save(); render(); return; }
      const card = el.closest('.benefit-card') || el.closest('tr');
      el.classList.remove('invalid');
      el.removeAttribute('aria-invalid');
      if (el.dataset.bk === 'frequencyCount') {
        const invalid = el.value !== '' && (!Number.isFinite(Number(el.value)) || Number(el.value) <= 0);
        el.setAttribute('aria-invalid', invalid ? 'true' : 'false');
        const error = card && $('.benefit-frequency-error', card);
        if (error) error.hidden = !invalid;
      }
      if (b.peopleCount && b.frequencyCount && b.frequencyUnit) b.legacyMonthlyVolume = '';
      save();
      const r = benefitCalc(b);
      const cell = card && $('.benefit-row-saving', card);
      const isDone = Boolean(r && r.savedMonthly > 0);
      if (cell) {
        const rowFte = r ? (r.savedMonthly * 12) / F.meta.fteBase : 0;
        cell.textContent = r ? `月省 ${fmtN(r.savedMonthly)}h(約 ${fmtN(rowFte, 2)} FTE)` : '填完自動試算';
      }
      if (card) {
        card.classList.toggle('is-done', isDone);
        const numEl = card.querySelector('.ocr-gs-num');
        if (numEl) {
          numEl.classList.toggle('is-done', isDone);
          numEl.textContent = isDone ? '✓' : `${+el.dataset.b + 1}`;
        }
      }
      if (card && b.peopleCount && b.frequencyCount && b.frequencyUnit) $('.benefit-legacy-note', card)?.remove();
      updateFteSummaryCard(el.closest('.benefit-section') || root);
    }));
    $$('[data-delbenefit]', root).forEach(el => el.addEventListener('click', () => {
      S.benefits.splice(+el.dataset.delbenefit, 1);
      save(); render();
    }));
  }

  function updateFteSummaryCard(root) {
    if (hasMentorScenario(S)) {
      updateMentorCalcBars($('#view') || root);
      if (current() === 'wwwww') updateW();
    }
    const card = $('.fte-summary-card', root);
    if (!card) return;
    const tot = totalUserFte();
    const unitCostRes = $('#fteUnitCostResult', root);
    if (unitCostRes) {
      const sec = root?.classList?.contains('benefit-section') ? root : ($('.benefit-section', root) || root?.closest?.('.benefit-section'));
      const isOcrSec = sec?.dataset?.ocrBenefit === '1';
      const c = Number(isOcrSec ? S.ocr.ocrAnnualFteCost : S.form.annualFteCost);
      if (c > 0 && tot.validRows) {
        const yrAmt = tot.totalFte * c;
        const mcInfo = monthlyCasesState();
        const perCase = mcInfo.cases > 0 ? (tot.currentMonthly * (c / F.meta.fteBase)) / mcInfo.cases : null;
        const perCaseHtml = mcInfo.needsActualConfirm
          ? ' ｜ <span style="color:#b45309">多步驟請先填「全案每月實際件數」再換算每案成本</span>'
          : (perCase != null ? ` ｜ 現行每案處理成本約 <b>$${fmtN(Math.round(perCase), 0)}</b>` : '');
        unitCostRes.innerHTML = `<span>換算年效益：<b>$${fmtN(Math.round(yrAmt), 0)} 元/年</b>${perCaseHtml}</span>`;
      } else {
        unitCostRes.innerHTML = '<span>填寫量化時間後可自動換算年度人力金額與「現行每案處理成本」</span>';
      }
    }
    const items = $$('.fte-sum-item b', card);
    if (items.length >= 4) {
      items[0].textContent = tot.validRows ? fmtN(tot.currentMonthly) + ' 小時' : '—';
      items[1].textContent = tot.validRows ? fmtN(tot.futureMonthly) + ' 小時' : '—';
      items[2].textContent = tot.validRows ? fmtN(tot.totalMonthly) + ' 小時' : '—';
      items[3].textContent = tot.validRows ? fmtN(tot.totalFte, 2) + ' FTE' : '—';

      const badge = $('.fte-badge', card);
      const alertBox = $('.fte-alert-box', root);
      if (tot.validRows) {
        const info = fteStatusInfo(tot.totalFte);
        if (badge) {
          badge.className = 'fte-badge ' + info.cls;
          badge.textContent = info.tip;
          badge.hidden = false;
        }
        if (alertBox) {
          alertBox.innerHTML = info.alert;
          alertBox.hidden = !info.alert;
        }
      } else {
        if (badge) {
          badge.className = 'fte-badge';
          badge.textContent = '';
          badge.hidden = true;
        }
        if (alertBox) {
          alertBox.innerHTML = '';
          alertBox.hidden = true;
        }
      }
    }
  }

  function bindActs(root, id, node) {
    $$('[data-ref-id]', root).forEach(inp => inp.addEventListener('input', () => {
      const rid = inp.dataset.refId;
      const rk = inp.dataset.refK;
      if (!rid || !rk) return;
      S._referralForms = S._referralForms || {};
      S._referralForms[rid] = S._referralForms[rid] || {};
      S._referralForms[rid][rk] = inp.value;
      save();
    }));

    // 分支條件、支線標籤、支線步驟欄位即時雙向同步（支援開頭 -1、第 1 層與第 2 層子分支）
    $$('[data-branch-cond]', root).forEach(inp => inp.addEventListener('input', () => {
      const bKey = inp.dataset.branchCond;
      const br = getBranchOwner(bKey);
      if (br) {
        br.condition = inp.value;
        syncWorkflowToState(); save(); updateWorkflowDiagramPreview();
      }
    }));
    $$('[data-branch-label]', root).forEach(inp => inp.addEventListener('input', () => {
      const raw = inp.dataset.branchLabel || '';
      const parts = raw.includes('|') ? raw.split('|') : raw.split(':');
      const bKey = parts[0];
      const pIdx = Number(parts[1]);
      const path = getBranchOwner(bKey)?.paths?.[pIdx];
      if (path) {
        path.label = inp.value;
        syncWorkflowToState(); save(); updateWorkflowDiagramPreview();
      }
    }));
    $$('[data-b-step]', root).forEach(inp => inp.addEventListener('input', () => {
      const raw = inp.dataset.bStep || '';
      const parts = raw.includes('|') ? raw.split('|') : raw.split(':');
      const bKey = parts[0];
      const pIdx = Number(parts[1]);
      const bIdx = Number(parts[2]);
      const field = inp.dataset.bField;
      const bs = getBranchOwner(bKey)?.paths?.[pIdx]?.steps?.[bIdx];
      if (bs && field) {
        bs[field] = inp.value;
        syncWorkflowToState(); save(); updateWorkflowDiagramPreview();
      }
    }));

    // 右側即時流程預覽：事件委派（支援動態重繪後仍可點擊編輯、箭頭點＋插入步驟/分支與切換檢視模式）
    const focusLeftWorkflowInput = (selector) => {
      requestAnimationFrame(() => {
        const el = document.querySelector(selector);
        if (!el) return;
        const card = el.closest('.workflow-step-card, .workflow-branch-box, .branch-step-item, .branch-path-card') || el;
        card.scrollIntoView({ behavior: 'smooth', block: 'center' });
        card.classList.remove('v3-flash-highlight');
        void card.offsetWidth;
        card.classList.add('v3-flash-highlight');
        setTimeout(() => card.classList.remove('v3-flash-highlight'), 1400);
        setTimeout(() => { try { el.focus({ preventScroll: true }); } catch { el.focus(); } }, 220);
      });
    };
    const closeFlowInsertMenu = () => {
      const old = document.getElementById('flowInsertPopover');
      if (old) old.remove();
    };
    const createDefaultBranchObj = (kind, isEntry = false) => (
      kind === 'parallel'
        ? {
            kind: 'parallel',
            condition: isEntry ? '不同進件入口同時進行' : '',
            paths: isEntry
              ? [blankBranchPath(''), blankBranchPath('')]
              : [blankBranchPath(''), blankBranchPath('')]
          }
        : {
            kind: 'decision',
            condition: '',
            paths: [blankBranchPath(''), blankBranchPath('')]
          }
    );
    const openFlowInsertMenu = (triggerBtn) => {
      const prev = document.getElementById('flowInsertPopover');
      const isSame = prev && prev._anchorBtn === triggerBtn;
      closeFlowInsertMenu();
      if (isSame) return;

      const scope = triggerBtn.dataset.insertScope || 'main'; // 'main' | 'branch'
      const insertIdx = Number(triggerBtn.dataset.insertIdx);
      const branchOwnerKey = triggerBtn.dataset.branchOwnerKey ?? triggerBtn.dataset.branchStepIdx ?? '';
      const bInsertOwner = triggerBtn.dataset.bInsertOwner ?? '';
      const bInsertPath = Number(triggerBtn.dataset.bInsertPath);
      const canBranch = triggerBtn.dataset.canBranch === '1';
      const isSubBranch = scope === 'branch';
      const colKind = triggerBtn.dataset.colKind || 'asis';

      const menu = document.createElement('div');
      menu.id = 'flowInsertPopover';
      menu.className = 'flow-insert-menu';
      menu._anchorBtn = triggerBtn;
      menu.innerHTML = `
        <button type="button" class="flow-insert-menu-item" data-pop-act="step-both">
          <span class="fim-ico">＋</span>
          <span>插入新步驟</span>
        </button>
        ${colKind === 'tobe' ? `
          <button type="button" class="flow-insert-menu-item is-ai" data-pop-act="step-tobe">
            <span class="fim-ico">✨</span>
            <span>僅 AI 後新增步驟</span>
          </button>` : ''}
        ${canBranch ? `
          <div class="flow-insert-menu-sep"></div>
          <button type="button" class="flow-insert-menu-item" data-pop-act="branch-decision">
            <span class="fim-ico">◇</span>
            <span>${isSubBranch ? '加入子分支(依條件分流)' : '加入分支(依條件分流)'}</span>
          </button>
          <button type="button" class="flow-insert-menu-item" data-pop-act="branch-parallel">
            <span class="fim-ico">∥</span>
            <span>${isSubBranch ? '加入子分支(同時進行)' : '加入分支(同時進行)'}</span>
          </button>` : ''}
      `;
      document.body.appendChild(menu);

      const rect = triggerBtn.getBoundingClientRect();
      const mw = menu.offsetWidth || 216;
      const mh = menu.offsetHeight || 120;
      let left = rect.left + rect.width / 2 - mw / 2;
      left = Math.max(10, Math.min(window.innerWidth - mw - 10, left));
      let top = rect.bottom + 6;
      if (top + mh > window.innerHeight - 10) top = Math.max(10, rect.top - mh - 6);
      menu.style.left = `${Math.round(left)}px`;
      menu.style.top = `${Math.round(top)}px`;

      menu.addEventListener('click', (mev) => {
        const item = mev.target.closest('[data-pop-act]');
        if (!item) return;
        mev.preventDefault();
        mev.stopPropagation();
        const act = item.dataset.popAct;
        closeFlowInsertMenu();
        if (act === 'step-both' || act === 'step-tobe') {
          const stg = act === 'step-tobe' ? 'tobe_only' : 'both';
          const isFlowFirst = (S._wLayoutMode || 'flow') === 'flow';
          if (scope === 'branch') {
            const path = getBranchOwner(bInsertOwner)?.paths?.[bInsertPath];
            if (path) {
              path.steps = Array.isArray(path.steps) ? path.steps : [];
              const safeIdx = Math.max(0, Math.min(path.steps.length, Number.isFinite(insertIdx) ? insertIdx : path.steps.length));
              path.steps.splice(safeIdx, 0, blankWorkflowStep(stg));
              if (isFlowFirst) {
                S._flowInspector = {
                  type: 'step',
                  ownerKey: String(bInsertOwner),
                  stepIdx: String(bInsertOwner) === '-1' ? -1 : Number(String(bInsertOwner).split(':')[0]),
                  pathIdx: bInsertPath,
                  bStepIdx: safeIdx,
                  displayCode: ''
                };
              }
              syncWorkflowToState(); save(); render();
              if (isFlowFirst) {
                requestAnimationFrame(() => {
                  const panel = $('#v5FlowEditModal');
                  if (panel && !panel.hidden) panel.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
                  const firstIn = $('#v5FlowEditModalDialog')?.querySelector('input:not([type="checkbox"]):not([type="radio"]):not([disabled]), textarea:not([disabled])');
                  if (firstIn) { try { firstIn.focus({ preventScroll: true }); } catch { firstIn.focus(); } }
                });
              } else focusLeftWorkflowInput(`input[data-b-step="${bInsertOwner}|${bInsertPath}|${safeIdx}"][data-b-field="name"]`);
            }
          } else {
            S.workflowSteps = Array.isArray(S.workflowSteps) ? S.workflowSteps : [];
            const safeIdx = Math.max(0, Math.min(S.workflowSteps.length, Number.isFinite(insertIdx) ? insertIdx : S.workflowSteps.length));
            S.workflowSteps.splice(safeIdx, 0, blankWorkflowStep(stg));
            if (isFlowFirst) {
              S._flowInspector = { type: 'step', ownerKey: String(safeIdx), stepIdx: safeIdx, pathIdx: -1, bStepIdx: -1, displayCode: '' };
            }
            syncWorkflowToState(); save(); render();
            if (isFlowFirst) {
              requestAnimationFrame(() => {
                const panel = $('#v5FlowEditModal');
                if (panel && !panel.hidden) panel.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
                const firstIn = $('#v5FlowEditModalDialog')?.querySelector('input:not([type="checkbox"]):not([type="radio"]):not([disabled]), textarea:not([disabled])');
                if (firstIn) { try { firstIn.focus({ preventScroll: true }); } catch { firstIn.focus(); } }
              });
            } else focusLeftWorkflowInput(`input[data-step-idx="${safeIdx}"][data-step-field="name"]`);
          }
        } else if (act === 'branch-decision' || act === 'branch-parallel') {
          const kind = act === 'branch-parallel' ? 'parallel' : 'decision';
          const isEntry = String(branchOwnerKey) === '-1';
          const isFlowFirst = (S._wLayoutMode || 'flow') === 'flow';
          if (setBranchOwner(branchOwnerKey, createDefaultBranchObj(kind, isEntry))) {
            if (isFlowFirst) {
              S._flowInspector = { type: 'branch', branchKey: String(branchOwnerKey) };
            }
            syncWorkflowToState(); save(); render();
            if (!isFlowFirst) focusLeftWorkflowInput(`input[data-branch-cond="${branchOwnerKey}"]`);
          }
        }
      });

      const onOutside = (oev) => {
        if (oev.target.closest('#flowInsertPopover') || oev.target === triggerBtn) return;
        closeFlowInsertMenu();
        document.removeEventListener('mousedown', onOutside, true);
        document.removeEventListener('keydown', onEsc, true);
      };
      const onEsc = (kev) => {
        if (kev.key === 'Escape') {
          closeFlowInsertMenu();
          document.removeEventListener('mousedown', onOutside, true);
          document.removeEventListener('keydown', onEsc, true);
        }
      };
      setTimeout(() => {
        document.addEventListener('mousedown', onOutside, true);
        document.addEventListener('keydown', onEsc, true);
      }, 0);
    };

    // v5.0 流程圖主導模式：右欄常駐即時摘要，步驟／分支編輯改採置中輕量彈窗
    const openFlowInspector = (sel, opts = {}) => {
      S._flowInspector = sel || null;
      const needsFullRender = Boolean(sel && (sel.type === 'who' || sel.type === 'tobe'));
      if (needsFullRender) {
        render();
      } else {
        updateFlowEditModal();
        updateFlowRightPanel();
        updateWorkflowDiagramPreview();
      }
      if (opts.scrollTop && !sel) {
        const anchor = $('#flowDiagramPreviewWrap');
        if (anchor) anchor.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
      if (sel && opts.focusInput !== false) {
        requestAnimationFrame(() => {
          const panel = $('#v5FlowEditModal');
          if (panel && !panel.hidden) {
            panel.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
          }
          const dialog = $('#v5FlowEditModalDialog');
          const firstInput = dialog?.querySelector('input:not([type="checkbox"]):not([type="radio"]):not([disabled]), textarea:not([disabled])');
          if (firstInput) { try { firstInput.focus({ preventScroll: true }); } catch { firstInput.focus(); } }
        });
      }
    };
    if (!window._fapgtFlowModalEscBound) {
      window._fapgtFlowModalEscBound = true;
      document.addEventListener('keydown', (kev) => {
        if (kev.key === 'Escape') {
          const modal = document.getElementById('v5FlowEditModal');
          if (modal && !modal.hidden) {
            S._flowInspector = null;
            updateFlowEditModal();
            updateFlowRightPanel();
            updateWorkflowDiagramPreview();
            return;
          }
          dismissUndoToast();
          return;
        }
        if ((kev.ctrlKey || kev.metaKey) && !kev.shiftKey && String(kev.key || '').toLowerCase() === 'z') {
          const tag = document.activeElement?.tagName;
          const isEditing = tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || document.activeElement?.isContentEditable;
          if (!isEditing && activeUndoFn) {
            kev.preventDefault();
            triggerActiveUndo();
          }
        }
      });
    }
    const jumpFlowMissing = (secKey, msgText = '') => {
      if (secKey === 'who' || secKey === 'v3-sec-1') {
        const whoCard = document.getElementById('v3-sec-1');
        if (whoCard) {
          ensureWorkflowStageExpanded(whoCard);
          whoCard.scrollIntoView({ behavior: 'smooth', block: 'start' });
          const inp = whoCard.querySelector('input:not([type=hidden]):not([disabled]), textarea:not([disabled])');
          if (inp) {
            try { inp.focus({ preventScroll: true }); } catch { inp.focus(); }
            inp.classList.add('flash-attention');
            setTimeout(() => inp.classList.remove('flash-attention'), 1500);
          }
          return;
        }
        openFlowInspector({ type: 'who' }, { scrollTop: true, focusInput: true });
        return;
      }
      if (secKey === 'what' || secKey === 'when' || secKey === 'v3-sec-2' || secKey === 'thing') {
        if (isMentorExclusive()) {
          const mTarget = $('#mentorStageOverview') || $('#mentorCourseSection') || $('#v3-sec-2');
          if (mTarget) {
            ensureWorkflowStageExpanded(mTarget);
            mTarget.scrollIntoView({ behavior: 'smooth', block: 'center' });
            const inp = mTarget.querySelector('input:not([type=hidden]):not([disabled]), textarea:not([disabled])');
            if (inp) {
              try { inp.focus({ preventScroll: true }); } catch { inp.focus(); }
              inp.classList.add('flash-attention');
              setTimeout(() => inp.classList.remove('flash-attention'), 1500);
            }
          }
          return;
        }
        const flat = collectFlatEditableSteps();
        const codeMatch = String(msgText || '').match(/步驟\s*([0-9A-Za-z.\-]+)/);
        const byCode = codeMatch ? flat.find(item => item.displayCode === codeMatch[1]) : null;
        const incomplete = byCode || flat.find(item => {
          const s = item.step;
          if (!(s.name || '').trim()) return true;
          if (s.stage !== 'asis_only' && s.isAiAssisted && !(s.aiHelp || '').trim()) return true;
          return false;
        }) || flat[0];
        if (incomplete) {
          openFlowInspector({
            type: 'step',
            ownerKey: incomplete.ownerKey,
            stepIdx: incomplete.stepIdx,
            pathIdx: incomplete.pathIdx,
            bStepIdx: incomplete.bStepIdx,
            displayCode: incomplete.displayCode
          }, { scrollTop: true, focusInput: true });
        }
        return;
      }
      if (secKey === 'where' || secKey === 'v3-sec-3') {
        const dsBox = document.querySelector('[data-field="dataSources"]');
        if (dsBox) {
          ensureWorkflowStageExpanded(dsBox);
          dsBox.scrollIntoView({ behavior: 'smooth', block: 'center' });
          const inp = dsBox.querySelector('input:not([type=hidden]):not([disabled])');
          if (inp) {
            try { inp.focus({ preventScroll: true }); } catch { inp.focus(); }
          }
          return;
        }
        openFlowInspector({ type: 'tobe' }, { scrollTop: true, focusInput: true });
        return;
      }
    };
    window._fapgtJumpFlowMissing = jumpFlowMissing;

    const previewWrap = $('#flowDiagramPreviewWrap', root);
    if (previewWrap && !previewWrap._flowBound) {
      previewWrap._flowBound = true;
      previewWrap.addEventListener('click', (ev) => {
        const insertBtn = ev.target.closest('[data-flow-insert-trigger="1"]');
        if (insertBtn) {
          ev.preventDefault();
          ev.stopPropagation();
          openFlowInsertMenu(insertBtn);
          return;
        }
        const stepHasFilledContent = (st) => {
          if (!st) return false;
          if ([st.name, st.action, st.pain, st.aiHelp, st.manualWork].some(v => String(v || '').trim())) return true;
          if (st.branch && Array.isArray(st.branch.paths) && st.branch.paths.length) return true;
          return false;
        };
        const branchHasFilledContent = (br) => {
          if (!br) return false;
          if (String(br.condition || '').trim()) return true;
          return (br.paths || []).some(p => String(p.label || '').trim() || (p.steps || []).some(stepHasFilledContent));
        };
        const delBranchBtn = ev.target.closest('[data-flow-del-branch="1"]');
        if (delBranchBtn) {
          ev.preventDefault();
          ev.stopPropagation();
          closeFlowInsertMenu();
          const bKey = delBranchBtn.dataset.bkey;
          const br = getBranchOwner(bKey);
          if (br) {
            const isSub = String(bKey).includes(':');
            const snapSteps = JSON.parse(JSON.stringify(S.workflowSteps));
            const snapEntry = JSON.parse(JSON.stringify(S.workflowEntryBranch || null));
            setBranchOwner(bKey, null);
            S._flowInspector = null;
            syncWorkflowToState(); save(); render();
            showUndoToast(isSub ? '已移除子分支' : '已移除分支', () => {
              S.workflowSteps = snapSteps;
              S.workflowEntryBranch = snapEntry;
              syncWorkflowToState(); save(); render();
            });
          }
          return;
        }
        const toggleSkipBtn = ev.target.closest('[data-flow-toggle-skip]');
        if (toggleSkipBtn) {
          ev.preventDefault();
          ev.stopPropagation();
          closeFlowInsertMenu();
          const bKey = toggleSkipBtn.dataset.bkey;
          const pIdx = Number(toggleSkipBtn.dataset.pathIdx);
          const toSkip = toggleSkipBtn.dataset.flowToggleSkip === '1';
          const br = getBranchOwner(bKey);
          if (br && Array.isArray(br.paths) && br.paths[pIdx]) {
            br.paths[pIdx].skipPath = toSkip;
            if (toSkip && S._flowInspector?.type === 'step' && String(S._flowInspector.ownerKey) === String(bKey) && Number(S._flowInspector.pathIdx) === pIdx) {
              S._flowInspector = null;
            }
            syncWorkflowToState(); save();
            updateWorkflowDiagramPreview();
            updateFlowRightPanel();
            updateW();
            toast(toSkip ? '已改為直接略過(貫穿線)' : '已恢復為可填寫步驟');
          }
          return;
        }
        const delBPathBtn = ev.target.closest('[data-flow-del-bpath="1"]');
        if (delBPathBtn) {
          ev.preventDefault();
          ev.stopPropagation();
          closeFlowInsertMenu();
          const bKey = delBPathBtn.dataset.bkey;
          const pIdx = Number(delBPathBtn.dataset.pathIdx);
          const br = getBranchOwner(bKey);
          if (br && Array.isArray(br.paths) && br.paths.length > 2 && br.paths[pIdx]) {
            const snapSteps = JSON.parse(JSON.stringify(S.workflowSteps));
            const snapEntry = JSON.parse(JSON.stringify(S.workflowEntryBranch || null));
            br.paths.splice(pIdx, 1);
            S._flowInspector = null;
            syncWorkflowToState(); save(); render();
            showUndoToast('已移除支線軌道', () => {
              S.workflowSteps = snapSteps;
              S.workflowEntryBranch = snapEntry;
              syncWorkflowToState(); save(); render();
            });
          }
          return;
        }
        const delStepBtn = ev.target.closest('[data-flow-del-step="1"]');
        if (delStepBtn) {
          ev.preventDefault();
          ev.stopPropagation();
          closeFlowInsertMenu();
          const ownerKey = delStepBtn.dataset.ownerKey;
          const sIdx = Number(delStepBtn.dataset.stepIdx);
          const pIdx = Number(delStepBtn.dataset.pathIdx);
          const bIdx = Number(delStepBtn.dataset.bstepIdx);
          if (pIdx >= 0 && bIdx >= 0) {
            const path = getBranchOwner(ownerKey)?.paths?.[pIdx];
            if (path && Array.isArray(path.steps) && path.steps.length > 1 && path.steps[bIdx]) {
              const snapSteps = JSON.parse(JSON.stringify(S.workflowSteps));
              const snapEntry = JSON.parse(JSON.stringify(S.workflowEntryBranch || null));
              const stName = (path.steps[bIdx].name || '').trim();
              path.steps.splice(bIdx, 1);
              S._flowInspector = null;
              syncWorkflowToState(); save(); render();
              showUndoToast(stName ? `已移除支線步驟「${stName.slice(0, 14)}」` : '已移除支線步驟', () => {
                S.workflowSteps = snapSteps;
                S.workflowEntryBranch = snapEntry;
                syncWorkflowToState(); save(); render();
              });
            }
          } else if (S.workflowSteps.length > 1 && S.workflowSteps[sIdx]) {
            const snapSteps = JSON.parse(JSON.stringify(S.workflowSteps));
            const snapEntry = JSON.parse(JSON.stringify(S.workflowEntryBranch || null));
            const stName = (S.workflowSteps[sIdx].name || '').trim();
            S.workflowSteps.splice(sIdx, 1);
            S._flowInspector = null;
            syncWorkflowToState(); save(); render();
            showUndoToast(stName ? `已移除步驟「${stName.slice(0, 14)}」` : `已移除步驟 2.${sIdx + 1}`, () => {
              S.workflowSteps = snapSteps;
              S.workflowEntryBranch = snapEntry;
              syncWorkflowToState(); save(); render();
            });
          }
          return;
        }
        const editBrEl = ev.target.closest('[data-flow-edit-branch]');
        if (editBrEl) {
          ev.preventDefault();
          ev.stopPropagation();
          closeFlowInsertMenu();
          const bKey = editBrEl.dataset.flowEditBranch;
          if ((S._wLayoutMode || 'flow') === 'flow') {
            openFlowInspector({ type: 'branch', branchKey: String(bKey) }, { focusInput: true });
          } else {
            focusLeftWorkflowInput(`input[data-branch-cond="${bKey}"]`);
          }
          return;
        }
        const focusLbl = ev.target.closest('[data-flow-focus-label]');
        if (focusLbl) {
          ev.preventDefault();
          ev.stopPropagation();
          closeFlowInsertMenu();
          const key = focusLbl.dataset.flowFocusLabel;
          if ((S._wLayoutMode || 'flow') === 'flow') {
            const [bKey] = String(key).split('|');
            openFlowInspector({ type: 'branch', branchKey: String(bKey) }, { focusInput: true });
          } else {
            focusLeftWorkflowInput(`input[data-branch-label="${key}"]`);
          }
          return;
        }
        const addBPathBtn = ev.target.closest('[data-flow-add-bpath="1"]');
        if (addBPathBtn) {
          ev.preventDefault();
          ev.stopPropagation();
          closeFlowInsertMenu();
          const bKey = addBPathBtn.dataset.bkey ?? addBPathBtn.dataset.stepIdx;
          const maxPaths = F.features?.maxBranchPaths || 3;
          const br = getBranchOwner(bKey);
          if (br && Array.isArray(br.paths) && br.paths.length < maxPaths) {
            br.paths.push(blankBranchPath(''));
            const newPi = br.paths.length - 1;
            const isFlowFirst = (S._wLayoutMode || 'flow') === 'flow';
            if (isFlowFirst) S._flowInspector = { type: 'branch', branchKey: String(bKey) };
            syncWorkflowToState(); save(); render();
            if (!isFlowFirst) focusLeftWorkflowInput(`input[data-branch-label="${bKey}|${newPi}"]`);
          }
          return;
        }
        const modeBtn = ev.target.closest('[data-flow-mode]');
        if (modeBtn) {
          ev.preventDefault();
          closeFlowInsertMenu();
          S._flowViewMode = modeBtn.dataset.flowMode || 'both';
          $$('[data-flow-mode]', previewWrap).forEach(b => b.classList.toggle('is-active', b.dataset.flowMode === S._flowViewMode));
          updateWorkflowDiagramPreview();
          return;
        }
        const densityBtn = ev.target.closest('[data-flow-density]');
        if (densityBtn) {
          ev.preventDefault();
          closeFlowInsertMenu();
          S._flowDensity = densityBtn.dataset.flowDensity || 'full';
          $$('[data-flow-density]', previewWrap).forEach(b => b.classList.toggle('is-active', b.dataset.flowDensity === S._flowDensity));
          updateWorkflowDiagramPreview();
          return;
        }
        const editCard = ev.target.closest('[data-flow-edit="1"]');
        if (editCard) {
          ev.preventDefault();
          closeFlowInsertMenu();
          const stepSpec = {
            ownerKey: editCard.dataset.ownerKey,
            stepIdx: Number(editCard.dataset.stepIdx),
            pathIdx: Number(editCard.dataset.pathIdx),
            bStepIdx: Number(editCard.dataset.bstepIdx),
            displayCode: editCard.dataset.flowCode || ''
          };
          if ((S._wLayoutMode || 'flow') === 'flow') {
            openFlowInspector(Object.assign({ type: 'step' }, stepSpec));
          } else {
            openFlowStepEditor(stepSpec);
          }
          return;
        }
        const addBtn = ev.target.closest('[data-act="add-workflow-step"]');
        if (addBtn) {
          ev.preventDefault();
          ev.stopPropagation();
          closeFlowInsertMenu();
          S.workflowSteps.push(blankWorkflowStep());
          const newIdx = S.workflowSteps.length - 1;
          const isFlowFirst = (S._wLayoutMode || 'flow') === 'flow';
          if (isFlowFirst) {
            S._flowInspector = { type: 'step', ownerKey: String(newIdx), stepIdx: newIdx, pathIdx: -1, bStepIdx: -1, displayCode: '' };
          }
          syncWorkflowToState(); save(); render();
          if (!isFlowFirst) focusLeftWorkflowInput(`input[data-step-idx="${newIdx}"][data-step-field="name"]`);
          return;
        }
        const addToBeBtn = ev.target.closest('[data-act="add-tobe-step"]');
        if (addToBeBtn) {
          ev.preventDefault();
          ev.stopPropagation();
          closeFlowInsertMenu();
          S.workflowSteps.push(blankWorkflowStep('tobe_only'));
          const newIdx = S.workflowSteps.length - 1;
          const isFlowFirst = (S._wLayoutMode || 'flow') === 'flow';
          if (isFlowFirst) {
            S._flowInspector = { type: 'step', ownerKey: String(newIdx), stepIdx: newIdx, pathIdx: -1, bStepIdx: -1, displayCode: '' };
          }
          syncWorkflowToState(); save(); render();
          if (!isFlowFirst) focusLeftWorkflowInput(`input[data-step-idx="${newIdx}"][data-step-field="name"]`);
        }
      });
      previewWrap.addEventListener('keydown', (ev) => {
        if (ev.key === 'Enter' || ev.key === ' ') {
          const editCard = ev.target.closest('[data-flow-edit="1"]');
          if (editCard) {
            ev.preventDefault();
            const stepSpec = {
              ownerKey: editCard.dataset.ownerKey,
              stepIdx: Number(editCard.dataset.stepIdx),
              pathIdx: Number(editCard.dataset.pathIdx),
              bStepIdx: Number(editCard.dataset.bstepIdx),
              displayCode: editCard.dataset.flowCode || ''
            };
            if ((S._wLayoutMode || 'flow') === 'flow') {
              openFlowInspector(Object.assign({ type: 'step' }, stepSpec));
            } else {
              openFlowStepEditor(stepSpec);
            }
          }
        }
      });
    }

    const quickBar = $('#flowQuickSetupBar', root);
    if (quickBar && !quickBar._quickBound) {
      quickBar._quickBound = true;
      quickBar.addEventListener('click', (ev) => {
        const chip = ev.target.closest('[data-quick-fi]');
        if (!chip) return;
        ev.preventDefault();
        const t = chip.dataset.quickFi;
        if (t === 'who' || t === 'tobe') openFlowInspector({ type: t }, { focusInput: true });
      });
    }

    // v5.0 右側流程即時摘要 ＋ 置中編輯彈窗（步驟／分支即時屬性編輯）共用事件委派
    const bindFlowInspectorEvents = (container) => {
      if (!container || container._inspBound) return;
      container._inspBound = true;
      const resolveStepFromForm = (formEl) => {
        if (!formEl) return null;
        const ownerKey = formEl.dataset.ownerKey;
        const sIdx = Number(formEl.dataset.stepIdx);
        const pIdx = Number(formEl.dataset.pathIdx);
        const bIdx = Number(formEl.dataset.bstepIdx);
        return (pIdx >= 0 && bIdx >= 0)
          ? getBranchOwner(ownerKey)?.paths?.[pIdx]?.steps?.[bIdx]
          : S.workflowSteps?.[sIdx];
      };
      const syncInspectorChange = () => {
        syncWorkflowToState();
        save();
        updateWorkflowDiagramPreview();
        updateW(); // 內含 updateFlowRightPanel()，同步右側摘要且不重繪彈窗（保留焦點）
      };

      container.addEventListener('input', (ev) => {
        const stepForm = ev.target.closest('[data-fi-form="step"]');
        if (stepForm) {
          const st = resolveStepFromForm(stepForm);
          if (!st) return;
          const field = ev.target.dataset.fiField;
          if (field) {
            st[field] = ev.target.value;
            if (field === 'name') {
              st.action = '';
            } else if (st.stage === 'tobe_only' && field === 'aiHelp') {
              st.name = ev.target.value;
            }
            syncInspectorChange();
          } else if (ev.target.dataset.fiCustomRole === '1') {
            st.roleCustom = ev.target.value;
            syncInspectorChange();
          }
          return;
        }
        const brForm = ev.target.closest('[data-fi-form="branch"]');
        if (brForm) {
          const br = getBranchOwner(brForm.dataset.bkey);
          if (!br) return;
          if (ev.target.dataset.fiBrCond === '1') {
            br.condition = ev.target.value;
            syncInspectorChange();
          } else if (ev.target.dataset.fiBrPathLabel !== undefined) {
            const pi = Number(ev.target.dataset.fiBrPathLabel);
            if (br.paths?.[pi]) {
              br.paths[pi].label = ev.target.value;
              syncInspectorChange();
            }
          }
        }
      });

      container.addEventListener('change', (ev) => {
        const stepForm = ev.target.closest('[data-fi-form="step"]');
        if (stepForm) {
          const st = resolveStepFromForm(stepForm);
          if (!st) return;
          if (ev.target.dataset.fiRole !== undefined) {
            const checked = Array.from(stepForm.querySelectorAll('input[data-fi-role]:checked')).map(cb => cb.dataset.fiRole);
            st.roles = checked;
            syncInspectorChange();
            return;
          }
          if (ev.target.dataset.fiNopain === '1') {
            const painTa = stepForm.querySelector('textarea[data-fi-field="pain"]');
            if (ev.target.checked) {
              st.pain = '無明顯痛點';
              if (painTa) { painTa.value = '無明顯痛點'; painTa.disabled = true; }
            } else {
              if (st.pain === '無明顯痛點') st.pain = '';
              if (painTa) { painTa.value = st.pain; painTa.disabled = false; painTa.focus(); }
            }
            syncInspectorChange();
            return;
          }
          if (ev.target.dataset.fiStage === '1') {
            const mv = ev.target.value;
            if (mv === 'asis_only') { st.stage = 'asis_only'; st.isAiAssisted = false; }
            else if (mv === 'tobe_only') { st.stage = 'tobe_only'; st.isAiAssisted = true; }
            else { st.stage = 'both'; st.isAiAssisted = (mv === 'ai'); }
            syncWorkflowToState(); save();
            updateFlowEditModal();
            updateWorkflowDiagramPreview();
            updateW();
            return;
          }
        }
        const brForm = ev.target.closest('[data-fi-form="branch"]');
        if (brForm) {
          const br = getBranchOwner(brForm.dataset.bkey);
          if (!br) return;
          if (ev.target.dataset.fiBrKind === '1') {
            br.kind = ev.target.value === 'parallel' ? 'parallel' : 'decision';
            syncWorkflowToState(); save();
            updateFlowEditModal();
            updateWorkflowDiagramPreview();
            updateW();
            return;
          }
          if (ev.target.dataset.fiBrPathEnd !== undefined) {
            const pi = Number(ev.target.dataset.fiBrPathEnd);
            if (br.paths?.[pi]) {
              br.paths[pi].endsFlow = ev.target.checked;
              syncInspectorChange();
            }
          }
          if (ev.target.dataset.fiBrPathSkip !== undefined) {
            const pi = Number(ev.target.dataset.fiBrPathSkip);
            if (br.paths?.[pi]) {
              br.paths[pi].skipPath = ev.target.checked;
              syncInspectorChange();
              updateFlowEditModal();
            }
          }
        }
      });

      container.addEventListener('click', (ev) => {
        const jumpBtn = ev.target.closest('[data-act="jump-flow-missing"]');
        if (jumpBtn) {
          ev.preventDefault();
          ev.stopPropagation();
          jumpFlowMissing(jumpBtn.dataset.missingKey, jumpBtn.textContent || '');
          return;
        }
        const openBtn = ev.target.closest('[data-act="open-flow-inspector"]');
        if (openBtn) {
          ev.preventDefault();
          ev.stopPropagation();
          const t = openBtn.dataset.fiType;
          if (t === 'summary') openFlowInspector(null);
          else if (t === 'who' || t === 'tobe') openFlowInspector({ type: t });
          else if (t === 'step') {
            openFlowInspector({
              type: 'step',
              ownerKey: openBtn.dataset.ownerKey,
              stepIdx: Number(openBtn.dataset.stepIdx),
              pathIdx: Number(openBtn.dataset.pathIdx),
              bStepIdx: Number(openBtn.dataset.bstepIdx),
              displayCode: openBtn.dataset.flowCode || ''
            });
          }
          return;
        }
        const addRoleBtn = ev.target.closest('[data-fi-add-role="1"]');
        if (addRoleBtn) {
          ev.preventDefault();
          const stepForm = addRoleBtn.closest('[data-fi-form="step"]');
          const st = resolveStepFromForm(stepForm);
          const inp = stepForm?.querySelector('input[data-fi-custom-role="1"]');
          const newRole = (inp?.value || '').trim();
          if (st && newRole) {
            if (!(S.users || []).some(u => (u.role || '').trim() === newRole)) {
              const emptyUser = (S.users || []).find(u => !(u.role || '').trim() && !(u.unit || '').trim());
              if (emptyUser) emptyUser.role = newRole;
              else S.users.push(Object.assign(blankUser(), { role: newRole }));
            }
            st.roles = Array.isArray(st.roles) ? st.roles : [];
            if (!st.roles.includes(newRole)) st.roles.push(newRole);
            st.roleCustom = '';
            syncWorkflowToState(); save();
            render();
            toast(`已新增角色「${newRole}」並同步至 1. 誰做這件事`);
          }
          return;
        }
        const skipPathBtn = ev.target.closest('[data-fi-skip-path="1"]');
        if (skipPathBtn) {
          ev.preventDefault();
          const stepForm = skipPathBtn.closest('[data-fi-form="step"]');
          const ownerKey = stepForm?.dataset.ownerKey;
          const pIdx = Number(stepForm?.dataset.pathIdx);
          const br = getBranchOwner(ownerKey);
          if (br && Array.isArray(br.paths) && br.paths[pIdx]) {
            br.paths[pIdx].skipPath = true;
            S._flowInspector = null;
            syncWorkflowToState(); save();
            updateFlowEditModal();
            updateWorkflowDiagramPreview();
            updateW();
            toast('已將此軌道改為直接略過(貫穿線)');
          }
          return;
        }
        const delStepBtn = ev.target.closest('[data-fi-del-step="1"]');
        if (delStepBtn) {
          ev.preventDefault();
          const stepForm = delStepBtn.closest('[data-fi-form="step"]');
          if (!stepForm) return;
          const ownerKey = stepForm.dataset.ownerKey;
          const sIdx = Number(stepForm.dataset.stepIdx);
          const pIdx = Number(stepForm.dataset.pathIdx);
          const bIdx = Number(stepForm.dataset.bstepIdx);
          if (pIdx >= 0 && bIdx >= 0) {
            const path = getBranchOwner(ownerKey)?.paths?.[pIdx];
            if (path && path.steps.length > 1) {
              const snapSteps = JSON.parse(JSON.stringify(S.workflowSteps));
              const snapEntry = JSON.parse(JSON.stringify(S.workflowEntryBranch || null));
              path.steps.splice(bIdx, 1);
              S._flowInspector = null;
              syncWorkflowToState(); save(); render();
              showUndoToast('已移除支線步驟', () => {
                S.workflowSteps = snapSteps;
                S.workflowEntryBranch = snapEntry;
                syncWorkflowToState(); save(); render();
              });
            }
          } else if (S.workflowSteps.length > 1) {
            const snapSteps = JSON.parse(JSON.stringify(S.workflowSteps));
            const snapEntry = JSON.parse(JSON.stringify(S.workflowEntryBranch || null));
            S.workflowSteps.splice(sIdx, 1);
            S._flowInspector = null;
            syncWorkflowToState(); save(); render();
            showUndoToast(`已移除步驟 2.${sIdx + 1}`, () => {
              S.workflowSteps = snapSteps;
              S.workflowEntryBranch = snapEntry;
              syncWorkflowToState(); save(); render();
            });
          }
          return;
        }
        const brForm = ev.target.closest('[data-fi-form="branch"]');
        if (brForm) {
          const bKey = brForm.dataset.bkey;
          const br = getBranchOwner(bKey);
          if (!br) return;
          if (ev.target.closest('[data-fi-br-add-path="1"]')) {
            ev.preventDefault();
            const maxPaths = F.features?.maxBranchPaths || 3;
            if (br.paths.length < maxPaths) {
              br.paths.push(blankBranchPath(''));
              syncWorkflowToState(); save();
              updateFlowEditModal();
              updateWorkflowDiagramPreview();
              updateW();
            }
            return;
          }
          const delPathBtn = ev.target.closest('[data-fi-br-del-path]');
          if (delPathBtn) {
            ev.preventDefault();
            const pi = Number(delPathBtn.dataset.fiBrDelPath);
            if (br.paths.length > 2) {
              const snapSteps = JSON.parse(JSON.stringify(S.workflowSteps));
              const snapEntry = JSON.parse(JSON.stringify(S.workflowEntryBranch || null));
              br.paths.splice(pi, 1);
              syncWorkflowToState(); save();
              updateFlowEditModal();
              updateWorkflowDiagramPreview();
              updateW();
              showUndoToast('已移除支線軌道', () => {
                S.workflowSteps = snapSteps;
                S.workflowEntryBranch = snapEntry;
                syncWorkflowToState(); save(); render();
              });
            }
            return;
          }
          if (ev.target.closest('[data-fi-br-del="1"]')) {
            ev.preventDefault();
            const snapSteps = JSON.parse(JSON.stringify(S.workflowSteps));
            const snapEntry = JSON.parse(JSON.stringify(S.workflowEntryBranch || null));
            setBranchOwner(bKey, null);
            S._flowInspector = null;
            syncWorkflowToState(); save(); render();
            showUndoToast('已移除分支', () => {
              S.workflowSteps = snapSteps;
              S.workflowEntryBranch = snapEntry;
              syncWorkflowToState(); save(); render();
            });
          }
        }
      });
    };
    bindFlowInspectorEvents($('#flowRightInspectorWrap', root));
    bindFlowInspectorEvents($('#v5FlowEditModal', root));

    root._actCtxId = id;
    root._actCtxNode = node;
    if (root._hasDelegatedActs) return;
    root._hasDelegatedActs = true;
    root.addEventListener('click', (ev) => {
      const el = ev.target && ev.target.closest ? ev.target.closest('[data-act]') : null;
      if (!el || !root.contains(el)) return;
      const id = root._actCtxId;
      const node = root._actCtxNode;
      const a = el.dataset.act;
      if (el.tagName !== 'INPUT' || (el.type !== 'checkbox' && el.type !== 'radio')) {
        ev.preventDefault();
      }
      if (a === 'back') back();
      else if (a === 'home') {
        save();
        introMode = true;
        render(true);
      }
      else if (a === 'pptx-preview-draft' || a === 'pptx-blank-template') {
        // 由全域單一委派統一處理，避免重繪失效或重複觸發
        return;
      }
      else if (a === 'new-proposal') {
        startNewProposalSafe();
      }
      else if (a === 'begin') {
        if (S.history.length > 0) {
          confirmReset();
          return;
        }
        clearImages().catch(err => console.warn('清除附件圖片失敗', err));
        S = blankState();
        go(F.start);
      }
      else if (a === 'toggle-w-stage') {
        const num = el.dataset.stageNum;
        if (num) {
          S._wCollapsed = S._wCollapsed || {};
          S._wCollapsed[num] = !S._wCollapsed[num];
          const collapsed = !!S._wCollapsed[num];
          const card = root.querySelector(`[data-workflow-stage="${num}"]`);
          if (card) {
            card.classList.toggle('is-collapsed', collapsed);
            el.textContent = collapsed ? '展開' : '收合';
            if (num === '2') {
              const sub = card.querySelector('.v5-canvas-subtools');
              if (sub) { sub.hidden = collapsed; sub.style.display = collapsed ? 'none' : 'flex'; }
              const modal = $('#v5FlowEditModal', root);
              if (modal) {
                if (collapsed) modal.hidden = true;
                else if (modal.innerHTML.trim()) modal.hidden = false;
              }
            }
            if (num === '1') $('#flowRoleSummaryWrap', root)?.classList.toggle('is-panel-collapsed', collapsed);
            if (num === '2') {
              $('#flowRightInspectorWrap', root)?.classList.toggle('is-panel-collapsed', collapsed);
              document.getElementById('mentorLivePanel')?.classList.toggle('is-panel-collapsed', Boolean(S._wCollapsed[2]));
            }
            const diagWrap = $('#flowDiagramPreviewWrap', root);
            if (diagWrap && diagWrap.dataset.workflowStage !== '2') {
              diagWrap.classList.toggle('is-panel-collapsed', !!(S._wCollapsed[1] && S._wCollapsed[2]));
            }
            if (num === '3') $('#wLiveBenefitPanel', root)?.classList.toggle('is-panel-collapsed', collapsed);
            if (num === '4') $('#wLiveMetaPanel', root)?.classList.toggle('is-panel-collapsed', collapsed);
            if (!collapsed) {
              scheduleAutoGrowAndFit(card, num === '2');
            }
          } else {
            render();
          }
        }
      }
      else if (a === 'toggle-sec-collapse') {
        const grp = el.dataset.secGroup;
        const key = el.dataset.secKey;
        if (grp && key) {
          S._secCollapsed = S._secCollapsed || {};
          S._secCollapsed[grp] = S._secCollapsed[grp] || {};
          S._secCollapsed[grp][key] = !S._secCollapsed[grp][key];
          const collapsed = !!S._secCollapsed[grp][key];
          const sec = el.closest('.v5-collapsible-sec');
          if (sec) {
            sec.classList.toggle('is-collapsed', collapsed);
            el.textContent = collapsed ? '展開' : '收合';
            const col = S._secCollapsed[grp];
            if (grp === 'ocrNew') {
              if (key === 'newBenefit') $('#ocrLiveBenefitPanel', root)?.classList.toggle('is-panel-collapsed', collapsed);
              else $('#ocrLiveDocsPanel', root)?.classList.toggle('is-panel-collapsed', !!(col.newDocs && col.newSummary && col.newFlow));
            } else if (grp === 'ocrExp') {
              if (key === 'expDocs') $('#ocrExpDocsPanel', root)?.classList.toggle('is-panel-collapsed', collapsed);
              else if (key === 'expBenefit') $('#ocrExpBenefitPanel', root)?.classList.toggle('is-panel-collapsed', collapsed);
            } else if (grp === 'ocrVerify') {
              $('#ocrLiveVerifyPanel', root)?.classList.toggle('is-panel-collapsed', collapsed);
            } else if (grp === 'km') {
              if (key === '1') $('#kmLiveDocsPanel', root)?.classList.toggle('is-panel-collapsed', collapsed);
              else if (key === '2') $('#kmLiveBenefitPanel', root)?.classList.toggle('is-panel-collapsed', collapsed);
            }
            if (!collapsed) scheduleAutoGrowAndFit(sec, false);
          } else {
            render();
          }
        }
      }
      else if (a === 'toggle-all-sec') {
        const grp = el.dataset.secGroup;
        if (grp) {
          S._secCollapsed = S._secCollapsed || {};
          const keysMap = {
            km: ['1', '2'],
            ocrNew: ['newDocs', 'newSummary', 'newFlow', 'newBenefit'],
            ocrExp: ['expDocs', 'expBenefit'],
            ocrVerify: ['1']
          };
          const keys = keysMap[grp] || [];
          S._secCollapsed[grp] = S._secCollapsed[grp] || {};
          const anyCol = keys.some(k => S._secCollapsed[grp][k]);
          keys.forEach(k => { S._secCollapsed[grp][k] = !anyCol; });
          render();
        }
      }
      else if (a === 'benefit-focus') {
        S.form.benefitFocus = el.dataset.focus || 'both';
        save();
        render();
      }
      else if (a === 'resume') { introMode = false; render(true); }
      else if (a === 'toggle-referral-form') {
        const rid = el.dataset.routeId;
        if (rid) {
          S._referralOpen = S._referralOpen || {};
          S._referralOpen[rid] = !S._referralOpen[rid];
          render();
        }
      }
      else if (a === 'referral-mailto' || a === 'referral-download' || a === 'referral-copy') {
        const rid = el.dataset.routeId;
        const routeObj = (F.nodes.triage?.options || []).find(o => o.id === rid) || { id: rid, label: '非 AI 需求', owner: '' };
        const rf = (S._referralForms && S._referralForms[rid]) || {};
        const formData = {
          unit: (rf.unit || S.form.dept || '').trim(),
          contact: (rf.contact || [S.form.name, S.form.ext].filter(Boolean).join(' ') || '').trim(),
          title: (rf.title || '').trim(),
          desc: (rf.desc || '').trim()
        };
        const text = buildNonAiReferralText(routeObj, formData);
        if (a === 'referral-mailto') {
          if (F.integrations?.referralWebhookUrl) {
            postIntegrationWebhook(F.integrations.referralWebhookUrl, { type: 'non_ai_referral', routeId: rid, routeLabel: routeObj.label, owner: routeObj.owner, formData });
          }
          openMailtoDraft({
            to: F.contacts?.[referralContactKey(rid)] || '',
            subject: `[非AI需求轉介] ${formData.title || routeObj.label}(${formData.unit || '提案單位'})`,
            body: text
          });
        } else if (a === 'referral-download') {
          downloadTextFile(`非AI需求轉介摘要_${formData.title || routeObj.label}.txt`, text);
        } else {
          copyTextToClipboard(text, '已複製轉介信件內容');
        }
      }
      else if (a === 'outcome-referral-mailto' || a === 'outcome-referral-download' || a === 'outcome-referral-copy') {
        const d = derived();
        const text = buildOutcomeReferralText(id, node, d);
        if (a === 'outcome-referral-mailto') {
          if (F.integrations?.referralWebhookUrl) {
            postIntegrationWebhook(F.integrations.referralWebhookUrl, { type: 'outcome_referral', outcomeId: id, title: node.title, aiPart: S.form.aiPart || '', trail: trail() });
          }
          openMailtoDraft({
            to: F.contacts?.[referralContactKey(id)] || '',
            subject: `[需求轉介諮詢] ${node.title}`,
            body: text
          });
        } else if (a === 'outcome-referral-download') {
          downloadTextFile(`需求轉介摘要_${node.title || id}.txt`, text);
        } else {
          copyTextToClipboard(text, '已複製轉介摘要內容');
        }
      }
      else if (a === 'next') onNext(id, node);
      else if (a === 'add-use-unit') {
        if (!S.form.useUnits) S.form.useUnits = [];
        S.form.useUnits.push(blankUseUnit());
        save();
        render();
      }
      else if (a === 'del-use-unit') {
        const idx = +el.dataset.useUnitIndex;
        if (S.form.useUnits && S.form.useUnits.length > 1) {
          S.form.useUnits.splice(idx, 1);
          if (S.form.useUnits[0]) {
            S.form.useDivision = S.form.useUnits[0].division;
            S.form.useDept = S.form.useUnits[0].dept;
            S.form.useTesterName = S.form.useUnits[0].testerName;
          }
          save();
          render();
        }
      }
      else if (a === 'adduser') { S.users.push(blankUser()); save(); render(); }
      else if (a === 'addbenefit') { S.benefits.push(blankBenefit()); save(); render(); }
      else if (a === 'add-data-source') { S.dataSources.push(blankDataSource()); save(); render(); }
      else if (a === 'apply-aipart-step1') {
        if (S.workflowSteps?.[0] && (S.form.aiPart || '').trim()) {
          S.workflowSteps[0].action = S.form.aiPart.trim();
          S._wCollapsed = S._wCollapsed || {};
          S._wCollapsed[2] = false;
          syncWorkflowToState(); save(); render();
          toast('已將先前填寫的工作內容帶入步驟 1');
        }
      }
      else if (a === 'add-entry-branch') {
        if (!S.workflowEntryBranch) {
          S.workflowEntryBranch = createDefaultBranchObj('parallel', true);
          syncWorkflowToState(); save(); render();
        }
      }
      else if (a === 'del-entry-branch') {
        if (S.workflowEntryBranch && confirm('確定要移除開頭的多入口分支嗎？')) {
          S.workflowEntryBranch = null;
          syncWorkflowToState(); save(); render();
        }
      }
      else if (a === 'add-step-branch') {
        const sIdx = Number(el.dataset.stepIdx);
        const st = S.workflowSteps?.[sIdx];
        if (st && !st.branch) {
          st.branch = createDefaultBranchObj('decision', false);
          syncWorkflowToState(); save(); render();
        }
      }
      else if (a === 'add-sub-branch') {
        const bKey = el.dataset.bkey;
        if (bKey && !getBranchOwner(bKey)) {
          setBranchOwner(bKey, createDefaultBranchObj('decision', false));
          syncWorkflowToState(); save(); render();
          focusLeftWorkflowInput(`input[data-branch-cond="${bKey}"]`);
        }
      }
      else if (a === 'apply-branch-preset') {
        const bKey = el.dataset.bkey ?? el.dataset.stepIdx;
        const br = getBranchOwner(bKey);
        const presetParts = (el.dataset.preset || '').split('|');
        if (br && Array.isArray(br.paths) && presetParts.length >= 2) {
          if (br.paths[0]) br.paths[0].label = presetParts[0];
          if (br.paths[1]) br.paths[1].label = presetParts[1];
          syncWorkflowToState(); save(); render();
        }
      }
      else if (a === 'del-step-branch') {
        const bKey = el.dataset.bkey ?? el.dataset.stepIdx;
        const isEntry = String(bKey) === '-1';
        const isSub = String(bKey).includes(':');
        const msg = isEntry ? '確定要移除開頭的多入口分支嗎？' : (isSub ? '確定要移除此子分支嗎？' : '確定要移除此步驟的分支嗎？');
        if (getBranchOwner(bKey) && confirm(msg)) {
          setBranchOwner(bKey, null);
          syncWorkflowToState(); save(); render();
        }
      }
      else if (a === 'set-branch-kind') {
        const bKey = el.dataset.bkey ?? el.dataset.stepIdx;
        const br = getBranchOwner(bKey);
        if (br) {
          br.kind = el.dataset.kind === 'parallel' ? 'parallel' : 'decision';
          syncWorkflowToState(); save(); render();
        }
      }
      else if (a === 'toggle-branch-ends') {
        const bKey = el.dataset.bkey ?? el.dataset.stepIdx;
        const pIdx = Number(el.dataset.pathIdx);
        const path = getBranchOwner(bKey)?.paths?.[pIdx];
        if (path) {
          path.endsFlow = el.type === 'checkbox' ? Boolean(el.checked) : !path.endsFlow;
          syncWorkflowToState(); save(); render();
        }
      }
      else if (a === 'add-branch-path') {
        const bKey = el.dataset.bkey ?? el.dataset.stepIdx;
        const maxPaths = F.features?.maxBranchPaths || 3;
        const br = getBranchOwner(bKey);
        if (br && Array.isArray(br.paths) && br.paths.length < maxPaths) {
          br.paths.push(blankBranchPath(''));
          syncWorkflowToState(); save(); render();
        }
      }
      else if (a === 'del-branch-path') {
        const bKey = el.dataset.bkey ?? el.dataset.stepIdx;
        const pIdx = Number(el.dataset.pathIdx);
        const br = getBranchOwner(bKey);
        if (br && Array.isArray(br.paths) && br.paths.length > 2) {
          br.paths.splice(pIdx, 1);
          syncWorkflowToState(); save(); render();
        }
      }
      else if (a === 'add-branch-step') {
        const bKey = el.dataset.bkey ?? el.dataset.stepIdx;
        const pIdx = Number(el.dataset.pathIdx);
        const path = getBranchOwner(bKey)?.paths?.[pIdx];
        if (path) {
          path.steps = Array.isArray(path.steps) ? path.steps : [];
          path.steps.push(blankWorkflowStep());
          syncWorkflowToState(); save(); render();
        }
      }
      else if (a === 'del-branch-step') {
        const bKey = el.dataset.bkey ?? el.dataset.stepIdx;
        const pIdx = Number(el.dataset.pathIdx);
        const bIdx = Number(el.dataset.bstepIdx);
        const path = getBranchOwner(bKey)?.paths?.[pIdx];
        if (path && Array.isArray(path.steps) && path.steps.length > 1) {
          path.steps.splice(bIdx, 1);
          syncWorkflowToState(); save(); render();
        }
      }
      else if (a === 'set-branch-step-ai') {
        const bKey = el.dataset.bkey ?? el.dataset.stepIdx;
        const pIdx = Number(el.dataset.pathIdx);
        const bIdx = Number(el.dataset.bstepIdx);
        const bs = getBranchOwner(bKey)?.paths?.[pIdx]?.steps?.[bIdx];
        if (bs) {
          const mode = el.dataset.mode;
          if (mode === 'asis_only') {
            bs.stage = 'asis_only';
            bs.isAiAssisted = false;
          } else if (mode === 'tobe_only') {
            bs.stage = 'tobe_only';
            bs.isAiAssisted = true;
          } else {
            bs.stage = 'both';
            bs.isAiAssisted = el.dataset.val === '1';
          }
          syncWorkflowToState(); save(); render();
        }
      }
      else if (a === 'add-workflow-step') {
        S.workflowSteps.push(blankWorkflowStep('both'));
        syncWorkflowToState();
        save();
        render();
      }
      else if (a === 'add-tobe-step') {
        S.workflowSteps.push(blankWorkflowStep('tobe_only'));
        syncWorkflowToState();
        save();
        render();
      }
      else if (a === 'duplicate-step-tobe') {
        const idx = Number(el.dataset.stepIdx);
        const src = S.workflowSteps?.[idx];
        if (src) {
          const dup = Object.assign(blankWorkflowStep('tobe_only'), {
            name: src.name || '',
            roles: Array.isArray(src.roles) ? [...src.roles] : [],
            roleCustom: src.roleCustom || '',
            system: src.system || '',
            frequency: src.frequency || '',
            isAiAssisted: false,
            aiHelp: src.action || src.name || '',
            manualWork: ''
          });
          S.workflowSteps.splice(idx, 0, dup);
          syncWorkflowToState();
          save();
          render();
          toast('已複製為「AI 後新增」步驟，請按 ↑ / ↓ 移到目標順序');
        }
      }
      else if (a === 'step-move-up') {
        const idx = Number(el.dataset.stepIdx);
        if (idx > 0) {
          [S.workflowSteps[idx - 1], S.workflowSteps[idx]] = [S.workflowSteps[idx], S.workflowSteps[idx - 1]];
          syncWorkflowToState();
          save();
          render();
        }
      }
      else if (a === 'step-move-down') {
        const idx = Number(el.dataset.stepIdx);
        if (idx < S.workflowSteps.length - 1) {
          [S.workflowSteps[idx], S.workflowSteps[idx + 1]] = [S.workflowSteps[idx + 1], S.workflowSteps[idx]];
          syncWorkflowToState();
          save();
          render();
        }
      }
      else if (a === 'step-del') {
        const idx = Number(el.dataset.stepIdx);
        if (S.workflowSteps.length > 1) {
          const snapSteps = JSON.parse(JSON.stringify(S.workflowSteps));
          const st = S.workflowSteps[idx];
          const stName = (st?.name || '').trim();
          S.workflowSteps.splice(idx, 1);
          syncWorkflowToState();
          save();
          render();
          showUndoToast(stName ? `已移除步驟「${stName.slice(0, 14)}」` : `已移除步驟 2.${idx + 1}`, () => {
            S.workflowSteps = snapSteps;
            syncWorkflowToState(); save(); render();
          });
        }
      }
      else if (a === 'toggle-step-role') {
        const idx = Number(el.dataset.stepIdx);
        const role = el.dataset.role;
        const step = S.workflowSteps[idx];
        if (step) {
          if (!Array.isArray(step.roles)) step.roles = [];
          const rIdx = step.roles.indexOf(role);
          if (rIdx >= 0) step.roles.splice(rIdx, 1);
          else step.roles.push(role);
          syncWorkflowToState();
          save();
          render();
        }
      }
      else if (a === 'step-no-pain') {
        const idx = Number(el.dataset.stepIdx);
        const step = S.workflowSteps[idx];
        if (step) {
          step.pain = el.checked ? '無明顯痛點' : '';
          syncWorkflowToState();
          save();
          render();
        }
      }
      else if (a === 'step-copy-role') {
        const idx = Number(el.dataset.stepIdx);
        if (idx > 0 && S.workflowSteps[idx] && S.workflowSteps[idx - 1]) {
          S.workflowSteps[idx].roles = Array.isArray(S.workflowSteps[idx - 1].roles) ? [...S.workflowSteps[idx - 1].roles] : [];
          S.workflowSteps[idx].roleCustom = S.workflowSteps[idx - 1].roleCustom || '';
          syncWorkflowToState();
          save();
          render();
        }
      }
      else if (a === 'km-pick-loc') {
        const idx = Number(el.dataset.kmDoc);
        const val = el.dataset.val || '';
        if (S.kmDocuments?.[idx] && val) {
          const cur = (S.kmDocuments[idx].location || '').trim();
          S.kmDocuments[idx].location = cur ? (cur.includes(val) ? cur : `${cur}、${val}`) : val;
          save();
          render();
        }
      }
      else if (a === 'toggle-all-w-stages') {
        S._wCollapsed = S._wCollapsed || {};
        const anyCollapsed = [1, 2, 3, 4].some(n => S._wCollapsed[n]);
        [1, 2, 3, 4].forEach(n => { S._wCollapsed[n] = !anyCollapsed; });
        render();
      }
      else if (a === 'step-copy-freq') {
        const idx = Number(el.dataset.stepIdx);
        if (idx > 0 && S.workflowSteps[idx] && S.workflowSteps[idx - 1]) {
          S.workflowSteps[idx].frequency = S.workflowSteps[idx - 1].frequency || '';
          syncWorkflowToState();
          save();
          render();
        }
      }
      else if (a === 'step-apply-freq-all') {
        const idx = Number(el.dataset.stepIdx);
        const freq = (S.workflowSteps[idx]?.frequency || '').trim();
        if (!freq) return toast('請先填寫此步驟的頻率再套用');
        S.workflowSteps.forEach(s => { s.frequency = freq; });
        syncWorkflowToState();
        save();
        render();
        toast('已將此頻率套用至全部步驟');
      }
      else if (a === 'toggle-step-assisted') {
        const idx = Number(el.dataset.stepIdx);
        const step = S.workflowSteps[idx];
        if (step) {
          step.isAiAssisted = el.checked;
          syncWorkflowToState();
          save();
          render();
        }
      }
      else if (a === 'import-workflow-benefits') {
        importWorkflowToBenefits();
      }
      else if (a === 'add-attachment-item') { S.attachments.push({ id: newId(), title: '', images: [] }); save(); render(); }
      else if (a === 'del-attachment-item') {
        const item = S.attachments.find(entry => entry.id === el.dataset.attachmentId);
        if (item) {
          item.images.forEach(img => removeImage(img.id).catch(err => console.warn('移除圖片失敗', err)));
          S.attachments = S.attachments.filter(entry => entry.id !== item.id);
          save(); render();
        }
      }
      else if (a === 'del-attachment-image') {
        const item = S.attachments.find(entry => entry.id === el.dataset.attachmentId);
        if (item) {
          item.images = item.images.filter(img => img.id !== el.dataset.imageId);
          removeImage(el.dataset.imageId).catch(err => console.warn('移除圖片失敗', err));
          save(); render();
        }
      }
      else if (a === 'del-data-source') {
        if (S.dataSources.length > 1) {
          S.dataSources.splice(+el.dataset.sourceIndex, 1);
        } else {
          S.dataSources = [blankDataSource()];
        }
        save(); render();
      }
      else if (a === 'adddoc') {
        S.ocr.docs.forEach(d => { d._collapsed = true; });
        const newDoc = blankDoc();
        newDoc._collapsed = false;
        S.ocr.docs.push(newDoc);
        save();
        render();
      }
      else if (a === 'toggle-ocr-card') {
        const idx = Number(el.dataset.cardIdx);
        const listKind = el.dataset.docList || 'doc';
        const list = listKind === 'expNew' ? S.ocr.newDocuments : S.ocr.docs;
        const card = $(listKind === 'expNew' ? `#ocr-expnew-card-${idx}` : `#ocr-doc-card-${idx}`);
        if (card && list && list[idx]) {
          const isCurrentlyCollapsed = card.classList.contains('is-collapsed');
          const nextState = !isCurrentlyCollapsed;
          list[idx]._collapsed = nextState;
          card.classList.toggle('is-collapsed', nextState);
          const body = $('.ocr-doc-card-body', card);
          if (body) body.hidden = nextState;
          const toggleBtns = $$(`[data-act="toggle-ocr-card"][data-doc-list="${listKind}"][data-card-idx="${idx}"]`, card);
          toggleBtns.forEach(btn => {
            if (btn.tagName === 'BUTTON') {
              btn.textContent = nextState ? '展開' : '收合';
            }
          });
          save();
        }
      }
      else if (a === 'toggle-ocr-verify-card') {
        const kind = el.dataset.fieldKind || 'doc';
        const idx = Number(el.dataset.docIdx);
        const list = kind === 'doc' ? S.ocr.docs : (kind === 'expNew' ? S.ocr.newDocuments : S.ocr.previousDocuments);
        const card = $(`#ocr-verify-card-${kind}-${idx}`);
        if (card && list && list[idx]) {
          const nextState = !card.classList.contains('is-collapsed');
          list[idx]._verifyCollapsed = nextState;
          card.classList.toggle('is-collapsed', nextState);
          const body = $('.ocr-doc-card-body', card);
          if (body) body.hidden = nextState;
          $$(`[data-act="toggle-ocr-verify-card"][data-field-kind="${kind}"][data-doc-idx="${idx}"]`, card).forEach(btn => {
            if (btn.tagName === 'BUTTON') btn.textContent = nextState ? '展開' : '收合';
          });
          save();
        }
      }
      else if (a === 'add-ocr-flow-group') {
        ensureOcrFlowGroups(S.ocr);
        S.ocr.sameFlowForAll = false;
        S.ocr.flowGroups.push(blankOcrFlowGroup([]));
        save();
        render();
      }
      else if (a === 'del-ocr-flow-group') {
        const gIdx = Number(el.dataset.fgIdx);
        if (Array.isArray(S.ocr.flowGroups) && S.ocr.flowGroups.length > 1) {
          S.ocr.flowGroups.splice(gIdx, 1);
          syncFlowGroupsToDocs();
          save();
          render();
        }
      }
      else if (a === 'ocr-fg-chip') {
        const gIdx = Number(el.dataset.fgIdx);
        const dk = el.dataset.dk;
        const val = el.dataset.val || '';
        const g = S.ocr.flowGroups?.[gIdx];
        if (g && dk) {
          g[dk] = val;
          syncFlowGroupsToDocs();
          save();
          const panel = el.closest('.ocr-systems-panel');
          const inp = panel?.querySelector(`input[data-flow-group="${gIdx}"][data-fg-key="${dk}"]`);
          if (inp) {
            inp.value = val;
            inp.classList.remove('invalid');
          }
          updateOcrGuidedStepDom(panel, g);
          updateOcrStatus();
        }
      }
      else if (a === 'apply-ocr-fg-preset') {
        const gIdx = Number(el.dataset.fgIdx);
        const preset = el.dataset.preset;
        const g = S.ocr.flowGroups?.[gIdx];
        if (g) {
          if (preset === 'api') {
            g.transferAB2 = '系統自動排程匯入／匯出';
            g.transferB2C = 'API 即時串接';
            g.transferCD = 'API 即時串接';
            g.noBranchB1 = true; g.transferAB1 = '無'; g.storageB1 = '無';
            toast('已套用「系統自動 API 串接」傳輸方式，請確認各系統儲存名稱');
          } else if (preset === 'folder') {
            g.transferAB2 = '人工上傳／下載';
            g.transferB2C = '共用資料夾交換';
            g.transferCD = '共用資料夾交換';
            g.noBranchB1 = true; g.transferAB1 = '無'; g.storageB1 = '無';
            toast('已套用「共用資料夾／批次交換」傳輸方式，請確認資料夾位置');
          } else if (preset === 'unsure') {
            g.transferAB2 = '待與智金處／IT 確認';
            g.transferB2C = '待與智金處／IT 確認';
            g.transferCD = '待與智金處／IT 確認';
            if (!String(g.storageB2 || '').trim()) g.storageB2 = '待與智金處／IT 確認';
            g.noBranchB1 = true; g.transferAB1 = '無'; g.storageB1 = '無';
            toast('已帶入「待與智金處／IT 確認」，補填文件來源與接收系統即可');
          }
          syncFlowGroupsToDocs();
          save();
          render();
        }
      }
      else if (a === 'ocr-sys-chip') {
        const idx = Number(el.dataset.docIdx);
        const listKind = el.dataset.docList || 'doc';
        const dk = el.dataset.dk;
        const val = el.dataset.val || '';
        const list = listKind === 'expNew' ? S.ocr.newDocuments : S.ocr.docs;
        const dst = list?.[idx];
        if (dst && dk) {
          dst[dk] = val;
          syncDocLegacySystems(dst);
          save();
          const panel = el.closest('.ocr-systems-panel');
          const inp = panel?.querySelector(`input[data-doc-list="${listKind}"][data-doc="${idx}"][data-dk="${dk}"]`);
          if (inp) {
            inp.value = val;
            inp.classList.remove('invalid');
          }
          updateOcrGuidedStepDom(panel, dst);
          updateOcrStatus();
        }
      }
      else if (a === 'apply-ocr-sys-preset') {
        const idx = Number(el.dataset.docIdx);
        const listKind = el.dataset.docList || 'doc';
        const preset = el.dataset.preset;
        const list = listKind === 'expNew' ? S.ocr.newDocuments : S.ocr.docs;
        const dst = list?.[idx];
        if (dst) {
          if (preset === 'api') {
            dst.transferAB2 = '系統自動排程匯入／匯出';
            dst.transferB2C = 'API 即時串接';
            dst.transferCD = 'API 即時串接';
            dst.noBranchB1 = true; dst.transferAB1 = '無'; dst.storageB1 = '無';
            toast('已套用「系統自動 API 串接」傳輸方式，請確認各系統儲存名稱');
          } else if (preset === 'folder') {
            dst.transferAB2 = '人工上傳／下載';
            dst.transferB2C = '共用資料夾交換';
            dst.transferCD = '共用資料夾交換';
            dst.noBranchB1 = true; dst.transferAB1 = '無'; dst.storageB1 = '無';
            toast('已套用「共用資料夾／批次交換」傳輸方式，請確認資料夾位置');
          } else if (preset === 'unsure') {
            dst.transferAB2 = '待與智金處／IT 確認';
            dst.transferB2C = '待與智金處／IT 確認';
            dst.transferCD = '待與智金處／IT 確認';
            if (!String(dst.storageB2 || '').trim()) dst.storageB2 = '待與智金處／IT 確認';
            dst.noBranchB1 = true; dst.transferAB1 = '無'; dst.storageB1 = '無';
            toast('已帶入「待與智金處／IT 確認」，補填文件來源與接收系統即可');
          }
          syncDocLegacySystems(dst);
          save();
          render();
        }
      }
      else if (a === 'copy-first-ocr-sys') {
        const idx = Number(el.dataset.docIdx);
        const listKind = el.dataset.docList || 'doc';
        const list = listKind === 'expNew' ? S.ocr.newDocuments : S.ocr.docs;
        const src = list[0] || S.ocr.docs[0];
        const dst = list[idx];
        if (src && dst && idx > 0) {
          ['sourceA', 'noBranchB1', 'transferAB1', 'storageB1', 'transferAB2', 'storageB2', 'transferB2C', 'transferCD', 'storageD'].forEach(k => {
            dst[k] = src[k];
          });
          syncDocLegacySystems(dst);
          save();
          render();
          toast(`已將第 1 項文件的串接系統與儲存位置套用至第 ${idx + 1} 項文件！`);
        }
      }
      else if (a === 'move-ocr-doc') {
        const index = Number(el.dataset.docIndex);
        const listKind = el.dataset.docList || 'doc';
        const list = listKind === 'expNew' ? S.ocr.newDocuments : S.ocr.docs;
        const target = index + Number(el.dataset.direction);
        if (list && target >= 0 && target < list.length) {
          [list[index], list[target]] = [list[target], list[index]];
          save(); render();
        }
      }
      else if (a === 'toggle-ocr-info') {
        const panel = $('[data-ocr-info-panel]', root);
        if (panel) {
          panel.hidden = !panel.hidden;
          el.setAttribute('aria-expanded', String(!panel.hidden));
        }
      }
      else if (a === 'add-exp-doc') {
        if (el.dataset.expDoc === 'previous') {
          S.ocr.previousDocuments.push(blankExpansionDoc());
        } else {
          S.ocr.newDocuments.forEach(d => { d._collapsed = true; });
          const nd = blankDoc();
          nd._collapsed = false;
          S.ocr.newDocuments.push(nd);
        }
        save(); render();
      }
      else if (a === 'sync-exp-fields-to-target') {
        const doc = S.ocr.previousDocuments[+el.dataset.expIndex];
        if (doc) {
          const validItems = (doc.fieldItems || []).filter(f => String(f.name || '').trim() && f.change !== '刪除');
          if (!validItems.length) {
            toast('請先在上方填寫至少 1 個「保留、新增或修改」的欄位名稱');
          } else {
            const existingMap = new Map();
            (doc.targetFields || []).forEach(tf => {
              const k = String(tf.name || '').trim();
              if (k) existingMap.set(k, tf);
            });
            doc.targetFields = validItems.map(f => {
              const targetName = (f.change === '修改' && String(f.newName || '').trim()) ? String(f.newName).trim() : String(f.name).trim();
              const prevTf = existingMap.get(targetName) || existingMap.get(String(f.name).trim());
              const changeNote = f.change === '修改'
                ? `原欄位「${String(f.name).trim()}」修改為「${targetName}」`
                : `欄位狀態：${f.change || '保留'}`;
              return normalizeOcrField({
                name: targetName,
                hasPii: prevTf?.hasPii || '',
                maskedContent: prevTf?.maskedContent || '',
                exampleAnswer: prevTf?.exampleAnswer || '',
                notes: prevTf?.notes ? (prevTf.notes.includes(changeNote) ? prevTf.notes : `${changeNote}；${prevTf.notes}`) : changeNote
              });
            });
            save();
            render();
            toast(`已同步 ${doc.targetFields.length} 個欄位至下方驗測清單！`);
          }
        }
      }
      else if (a === 'del-exp-doc') {
        const docs = el.dataset.expDoc === 'previous' ? S.ocr.previousDocuments : S.ocr.newDocuments;
        if (el.dataset.expDoc === 'new' || docs.length > 1) docs.splice(+el.dataset.expIndex, 1);
        save(); render();
      }
      else if (a === 'add-exp-field') {
        const docs = el.dataset.expDoc === 'previous' ? S.ocr.previousDocuments : S.ocr.newDocuments;
        docs[+el.dataset.expIndex]?.fieldItems.push(blankExpansionField(el.dataset.expDoc === 'previous' ? '新增' : '保留'));
        save(); render();
      }
      else if (a === 'del-exp-field') {
        const docs = el.dataset.expDoc === 'previous' ? S.ocr.previousDocuments : S.ocr.newDocuments;
        const fields = docs[+el.dataset.expIndex]?.fieldItems;
        if (fields && fields.length > 1) fields.splice(+el.dataset.expField, 1);
        save(); render();
      }
      else if (a === 'add-situation') { S.situations.push(blankSituation()); save(); render(); }
      else if (a === 'del-situation') {
        if (S.situations.length > 1) S.situations.splice(+el.dataset.situationIndex, 1);
        save(); render();
      }
      else if (a === 'add-km-doc') { S.kmDocuments.push(blankKmDocument()); save(); render(); }
      else if (a === 'del-km-doc') {
        if (S.kmDocuments.length > 1) {
          const index = +el.dataset.kmDocIndex;
          const snapDocs = JSON.parse(JSON.stringify(S.kmDocuments));
          const docName = (S.kmDocuments[index]?.name || '').trim();
          S.kmDocuments.splice(index, 1);
          save(); render();
          showUndoToast(docName ? `已移除文件「${docName.slice(0, 14)}」` : `已移除第 ${index + 1} 筆文件`, () => {
            S.kmDocuments = snapDocs;
            save(); render();
          });
        }
      }
      else if (a === 'add-resource') {
        const rows = el.dataset.resource === 'system' ? S.systems : S.piiItems;
        rows.push(el.dataset.resource === 'system' ? blankSystem() : blankPiiItem()); save(); render();
      }
      else if (a === 'del-resource') {
        const isSys = el.dataset.resource === 'system';
        const rows = isSys ? S.systems : S.piiItems;
        if (rows.length > 1) {
          const snap = JSON.parse(JSON.stringify(rows));
          rows.splice(+el.dataset.index, 1);
          save(); render();
          showUndoToast(isSys ? '已移除系統串接明細' : '已移除個資項目', () => {
            if (isSys) S.systems = snap;
            else S.piiItems = snap;
            save(); render();
          });
        }
      }
      else if (a === 'apply-last-contact') {
        const last = loadLastContact();
        if (last) {
          ['division', 'dept', 'section', 'name', 'ext'].forEach(k => {
            if (last[k]) S.form[k] = last[k];
          });
          save(); render();
          toast('已沿用上次填寫的聯絡資訊');
        }
      }
      else if (a === 'ftefill-users') fteFillUsers();
      else if (a === 'v3-chip') {
        const text = el.dataset.chipText || '';
        if (!text) return;
        if (el.dataset.chipTarget === 'form' && el.dataset.chipKey) {
          const k = el.dataset.chipKey;
          const cur = String(S.form[k] || '').trim();
          S.form[k] = cur ? (cur.includes(text) ? cur : cur + '；' + text) : text;
          save(); render();
        } else if (el.dataset.chipTarget === 'step' && el.dataset.chipKey) {
          const idx = +el.dataset.stepIdx;
          const k = el.dataset.chipKey;
          const step = S.workflowSteps?.[idx];
          if (step) {
            const cur = String(step[k] || '').trim();
            step[k] = (cur && cur !== '無明顯痛點') ? (cur.includes(text) ? cur : cur + '；' + text) : text;
            syncWorkflowToState();
            save(); render();
          }
        }
      }
      else if (a === 'v3-jump-edit') {
        const target = el.dataset.target;
        if (target && N[target]) {
          const histIdx = S.history.lastIndexOf(target);
          if (histIdx >= 0) {
            introMode = false;
            S.history = S.history.slice(0, histIdx + 1);
            save();
            render(true);
          } else {
            go(target);
          }
        }
      }
      else if (a === 'set-w-layout-mode') {
        const nextMode = el.dataset.wMode === 'form' ? 'form' : 'flow';
        if (S._wLayoutMode !== nextMode) {
          S._wLayoutMode = nextMode;
          S._flowInspector = null;
          save();
          render();
        }
      }
      else if (a === 'set-ocr-expansion') {
        const nextVal = el.dataset.ocrExp === '是' ? '是' : '否';
        if (S.ocr.isExpansion !== nextVal) {
          S.ocr.isExpansion = nextVal;
          S.ocr.sampleAck = false;
          ensureOcrFlowGroups(S.ocr);
          syncFlowGroupsToDocs();
          save();
          render();
        }
      }
      else if (a === 'open-flow-inspector') {
        const t = el.dataset.fiType;
        if (t === 'summary') openFlowInspector(null);
        else if (t === 'who' || t === 'tobe') openFlowInspector({ type: t }, { focusInput: true });
        else if (t === 'step') {
          openFlowInspector({
            type: 'step',
            ownerKey: el.dataset.ownerKey,
            stepIdx: Number(el.dataset.stepIdx),
            pathIdx: Number(el.dataset.pathIdx),
            bStepIdx: Number(el.dataset.bstepIdx),
            displayCode: el.dataset.flowCode || ''
          });
        }
      }
      else if (a === 'v3-scroll-to') {
        const tId = el.dataset.target;
        if (current() === 'wwwww' && (S._wLayoutMode || 'flow') === 'flow' && tId === 'v3-sec-3') {
          jumpFlowMissing(tId);
        } else {
          const targetEl = document.getElementById(tId);
          if (targetEl) {
            ensureWorkflowStageExpanded(targetEl);
            targetEl.scrollIntoView({ behavior: 'smooth', block: 'start' });
          }
        }
      }
      else if (a === 'set-user-count') {
        const n = Math.max(1, Math.min(15, parseInt(el.dataset.count, 10) || 1));
        setUserCountSafe(n);
      }
      else if (a === 'set-step-count') {
        const n = Math.max(1, Math.min(12, parseInt(el.dataset.count, 10) || 1));
        setStepCountSafe(n);
      }
      else if (a === 'set-step-ai') {
        const idx = +el.dataset.stepIdx;
        const st = S.workflowSteps?.[idx];
        if (st) {
          const mode = el.dataset.mode;
          if (mode === 'asis_only') {
            st.stage = 'asis_only';
            st.isAiAssisted = false;
          } else {
            if (st.stage === 'asis_only') st.stage = 'both';
            st.isAiAssisted = el.dataset.val === '1';
          }
          syncWorkflowToState();
          save(); render();
        }
      }
      else if (a === 'v3-toggle-ai-pill') {
        const idx = +el.dataset.stepIdx;
        if (S.workflowSteps?.[idx]) {
          S.workflowSteps[idx].isAiAssisted = !S.workflowSteps[idx].isAiAssisted;
          syncWorkflowToState();
          save(); render();
        }
      }
      else if (a === 'set-benefit-mode') {
        const idx = +el.dataset.b;
        const mode = el.dataset.mode;
        if (S.benefits?.[idx] && mode) {
          S.benefits[idx].calcMode = mode;
          save();
          render();
        }
      }
      else if (a === 'fill-ocr-sample-fields') {
        const idx = +el.dataset.docIdx;
        const kind = el.dataset.fieldKind || 'doc';
        const doc = kind === 'doc' ? S.ocr.docs[idx] : (kind === 'expNew' ? S.ocr.newDocuments[idx] : S.ocr.previousDocuments[idx]);
        if (doc) {
          const samples = [
            { name: '客戶姓名', hasPii: '有', maskedContent: '王○明(遮蔽中間字)', exampleAnswer: '王小明', notes: '僅遮蔽中間一字' },
            { name: '身分證字號', hasPii: '有', maskedContent: 'A123****89', exampleAnswer: 'A123456789', notes: '遮蔽第 5～8 碼' },
            { name: '申請日期', hasPii: '無', maskedContent: '', exampleAnswer: '2026/12/01', notes: '民國年統一轉西元年' },
            { name: '申貸金額', hasPii: '無', maskedContent: '', exampleAnswer: '1,500,000', notes: '僅取數字不含幣別' }
          ];
          const existing = Array.isArray(doc.targetFields) ? doc.targetFields.filter(f => (f.name || '').trim()) : [];
          doc.targetFields = existing.length ? [...existing, ...samples] : samples;
          save();
          render();
          toast('已帶入 4 筆常見欄位與個資遮蔽範例(可直接修改或刪除)');
        }
      }
      else if (a === 'add-ocr-field') {
        const idx = +el.dataset.docIdx;
        const kind = el.dataset.fieldKind || 'doc';
        const doc = kind === 'doc' ? S.ocr.docs[idx] : (kind === 'expNew' ? S.ocr.newDocuments[idx] : S.ocr.previousDocuments[idx]);
        if (doc) {
          if (!Array.isArray(doc.targetFields)) doc.targetFields = [];
          doc.targetFields.push(blankOcrField());
          save(); render();
        }
      }
      else if (a === 'del-ocr-field') {
        const idx = +el.dataset.docIdx;
        const fIdx = +el.dataset.fidx;
        const kind = el.dataset.fieldKind || 'doc';
        const doc = kind === 'doc' ? S.ocr.docs[idx] : (kind === 'expNew' ? S.ocr.newDocuments[idx] : S.ocr.previousDocuments[idx]);
        if (doc?.targetFields) {
          doc.targetFields.splice(fIdx, 1);
          save(); render();
        }
      }
      else if (a === 'batch-paste-ocr-fields') {
        const kind = el.dataset.docList || el.dataset.fieldKind || 'doc';
        const idx = Number(el.dataset.docIndex ?? el.dataset.docIdx);
        const doc = kind === 'doc' ? S.ocr.docs?.[idx] : (kind === 'expNew' ? S.ocr.newDocuments?.[idx] : S.ocr.previousDocuments?.[idx]);
        if (doc) {
          const fold = el.closest('.ocr-batch-paste-fold');
          const ta = fold ? fold.querySelector('textarea[data-batch-paste-input]') : null;
          const raw = String(ta?.value || '');
          const lines = raw
            .split(/\r?\n/)
            .map(line => line.trim().replace(/^\s*(?:\d+[.、)）]\s*|[-•*・]\s*)/, '').trim())
            .filter(Boolean);
          if (!lines.length) {
            toast('請先於上方文字框貼上欄位名稱(每行一個)');
            if (ta) ta.focus();
            return;
          }
          const rawExisting = Array.isArray(doc.targetFields) ? doc.targetFields : [];
          const hasRealRow = rawExisting.some(f =>
            String(f?.name || '').trim() ||
            String(f?.maskedContent || '').trim() ||
            String(f?.exampleAnswer || '').trim() ||
            String(f?.notes || '').trim()
          );
          const kept = hasRealRow ? rawExisting.map(normalizeOcrField) : [];
          const seenNames = new Set(kept.map(f => String(f.name || '').trim()).filter(Boolean));
          let addedCount = 0;
          lines.forEach(name => {
            if (seenNames.has(name)) return;
            seenNames.add(name);
            kept.push(normalizeOcrField({ name }));
            addedCount++;
          });
          if (addedCount === 0) {
            toast('貼上的欄位名稱皆已存在於清單中，未重複加入');
            return;
          }
          doc.targetFields = kept;
          if (ta) ta.value = '';
          save();
          render();
          toast(`已批次加入 ${addedCount} 個辨識欄位`);
        }
      }
      else if (a === 'toggle-ocr-tf-extra') {
        const item = el.closest('.ocr-tf-item');
        if (item) {
          const isOpen = item.classList.toggle('is-open');
          el.setAttribute('aria-expanded', isOpen ? 'true' : 'false');
        }
      }
      else if (a === 'del-ocr-layout-img') {
        const idx = +el.dataset.docIdx;
        const imgIdx = +el.dataset.imgIdx;
        const kind = el.dataset.fieldKind || 'doc';
        deleteOcrLayoutImage(idx, imgIdx, kind);
      }
      else if (a === 'pptx') {
        if (F.integrations?.proposalReportWebhookUrl) {
          const d = derived();
          const benOut = getNormalizedBenefitSummary(node.kind === 'FAST_OCR');
          postIntegrationWebhook(F.integrations.proposalReportWebhookUrl, {
            type: 'proposal_download',
            outcomeId: id,
            title: node.title,
            projectName: S.form.projectName || '',
            unit: [S.form.division, S.form.dept, S.form.section].filter(Boolean).join(' / '),
            contact: [S.form.name, S.form.ext].filter(Boolean).join(' '),
            fte: benOut.effectiveFte,
            route: d.route || '',
            trail: trail()
          });
        }
        downloadPptx();
      }
      else if (a === 'proposal-report-mailto') {
        const d = derived();
        const benOut = getNormalizedBenefitSummary(node.kind === 'FAST_OCR');
        const unitStr = [S.form.division, S.form.dept, S.form.section].filter(Boolean).join(' / ') || '(未填)';
        const contactStr = [S.form.name, S.form.ext].filter(Boolean).join(' ') || '(未填)';
        const benStr = benOut.webSummaryText || (S.form.benefit || '(未估算時間數據)');
        const bodyLines = [
          `【AI 提案結果回報】${S.form.projectName || '未命名專案'}`,
          `判斷結論：${node.title || ''}`,
          `建議辦理方式：${d.route || ''}`,
          `提案單位：${unitStr}`,
          `聯絡窗口：${contactStr}`,
          `預估效益：${benStr}`,
          '----------------------------------------',
          `作業流程概要：\n${typeof formatWorkflowSummaryText === 'function' ? formatWorkflowSummaryText() : ((S.workflowSteps || []).filter(x => x.name).map(x => x.name).join(' → ') || S.form.flow || '(見附件簡報)')}`,
          '----------------------------------------',
          '※ 請記得一併夾帶剛下載的提案申請表(.pptx)附件寄出。'
        ];
        openMailtoDraft({
          to: F.contacts?.aiIntake || '',
          subject: `[AI提案回報] ${S.form.projectName || '未命名專案'}(${S.form.dept || '提案單位'})`,
          body: bodyLines.join('\n')
        });
      }
      else if (a === 'reevaluate') confirmReset();
      else if (a === 'switch-standard') {
        S.form.ocrProposalType = 'AI 專案提案';
        S.form.route = '由智金處評估';
        go('wwwww');
      }
      else if (a === 'go-scenario') {
        S.history = ['triage', 'scenario'];
        S.step = 'scenario';
        save();
        render(true);
      }
      else if (a === 'copy-page-id') {
        const pageId = visiblePageId(id, node);
        if (pageId) {
          navigator.clipboard?.writeText(`[${pageId}]`);
          toast(`已複製頁面代號 [${pageId}]`);
        }
      }
    });
  }

  function bindOcr() {
    const view = $('#view');
    $$('input[name=isExpansion]', view).forEach(el => el.addEventListener('change', () => {
      S.ocr.isExpansion = el.value;
      ensureOcrFlowGroups(S.ocr);
      syncFlowGroupsToDocs();
      save();
      render();
    }));
    $$('input[name=sameFlowForAll]', view).forEach(el => el.addEventListener('change', () => {
      S.ocr.sameFlowForAll = el.value === 'yes';
      ensureOcrFlowGroups(S.ocr);
      if (!S.ocr.sameFlowForAll && S.ocr.flowGroups.length < 2) {
        S.ocr.flowGroups.push(blankOcrFlowGroup([]));
      }
      syncFlowGroupsToDocs();
      save();
      render();
    }));
    $$('[data-fg-assign]', view).forEach(el => el.addEventListener('change', () => {
      const gIdx = Number(el.dataset.fgAssign);
      const docIdx = Number(el.dataset.fgDocIdx);
      const groups = S.ocr.flowGroups || [];
      if (!groups[gIdx]) return;
      if (el.checked) {
        // 一份文件同時只歸屬一條流程，自動從其他流程移除
        groups.forEach((g, idx) => {
          g.docIndices = (g.docIndices || []).filter(di => di !== docIdx);
          if (idx === gIdx) g.docIndices.push(docIdx);
        });
      } else {
        groups[gIdx].docIndices = (groups[gIdx].docIndices || []).filter(di => di !== docIdx);
      }
      syncFlowGroupsToDocs();
      save();
      render();
    }));
    $$('[data-fg-temp-toggle]', view).forEach(el => el.addEventListener('change', () => {
      const gIdx = Number(el.dataset.fgTempToggle);
      const g = S.ocr.flowGroups?.[gIdx];
      if (!g) return;
      g.hasTempStorage = el.checked;
      if (!g.hasTempStorage) g.tempStorage = '';
      syncFlowGroupsToDocs();
      save();
      render();
    }));
    $$('[data-doc-temp-toggle]', view).forEach(el => el.addEventListener('change', () => {
      const dIdx = Number(el.dataset.docTempToggle);
      const list = el.dataset.docList === 'expNew' ? S.ocr.newDocuments : S.ocr.docs;
      const d = list?.[dIdx];
      if (!d) return;
      d.hasTempStorage = el.checked;
      if (!d.hasTempStorage) d.tempStorage = '';
      save();
      render();
    }));
    $$('[data-fg-b1-optout]', view).forEach(el => el.addEventListener('change', () => {
      const gIdx = Number(el.dataset.fgB1Optout);
      const g = S.ocr.flowGroups?.[gIdx];
      if (!g) return;
      g.noBranchB1 = el.checked;
      if (g.noBranchB1) {
        g.transferAB1 = '無';
        g.storageB1 = '無';
      } else {
        if (g.transferAB1 === '無') g.transferAB1 = '';
        if (g.storageB1 === '無') g.storageB1 = '';
      }
      syncFlowGroupsToDocs();
      save();
      render();
    }));
    $$('[data-flow-group][data-fg-custom]', view).forEach(el => el.addEventListener('input', () => {
      const gIdx = Number(el.dataset.flowGroup);
      const dk = el.dataset.fgCustom;
      const g = S.ocr.flowGroups?.[gIdx];
      if (!g || !dk) return;
      g[dk] = el.value;
      syncFlowGroupsToDocs();
      save();
      el.classList.remove('invalid');
      updateOcrGuidedStepDom(el.closest('.ocr-systems-panel'), g);
      updateOcrStatus();
    }));
    $$('[data-flow-group][data-fg-key]', view).forEach(el => {
      el.addEventListener(el.tagName === 'SELECT' ? 'change' : 'input', () => {
        const gIdx = Number(el.dataset.flowGroup);
        const dk = el.dataset.fgKey;
        const g = S.ocr.flowGroups?.[gIdx];
        if (!g || !dk) return;
        if (el.dataset.fgTransfer === '1') {
          const customInp = el.parentElement?.querySelector(`[data-fg-custom="${dk}"]`);
          if (el.value === '__other__') {
            if (customInp) {
              customInp.hidden = false;
              customInp.focus();
              g[dk] = customInp.value;
            } else {
              g[dk] = '';
            }
          } else {
            if (customInp) { customInp.hidden = true; customInp.value = ''; }
            g[dk] = el.value;
          }
        } else {
          g[dk] = el.value;
        }
        syncFlowGroupsToDocs();
        save();
        el.classList.remove('invalid');
        el.removeAttribute('aria-invalid');
        updateOcrGuidedStepDom(el.closest('.ocr-systems-panel'), g);
        updateOcrStatus();
      });
    });
    $$('input[name=expansionMode]', view).forEach(el => el.addEventListener('change', () => {
      if (S.ocr.expansionMode !== el.value) {
        S.ocr.expansionMode = el.value;
        S.ocr.sampleAck = false;
        save();
        render();
      }
    }));
    $$('input[name=hasNewFte]', view).forEach(el => el.addEventListener('change', () => {
      S.ocr.hasNewFte = el.value;
      save(); render();
    }));
    const ackEl = $('#ocrSampleAck', view);
    if (ackEl) {
      ackEl.addEventListener('change', () => {
        S.ocr.sampleAck = ackEl.checked;
        const wrap = $('#ocrSampleAckWrap', view);
        if (wrap) {
          wrap.classList.toggle('is-checked', ackEl.checked);
          if (ackEl.checked) wrap.classList.remove('invalid');
        }
        save();
      });
    }
    $$('[data-ocr-field]', view).forEach(el => {
      const evt = (el.tagName === 'SELECT' || el.type === 'radio') ? 'change' : 'input';
      el.addEventListener(evt, () => {
        const key = el.dataset.ocrField;
        S.ocr[key] = el.value;
        el.classList.remove('invalid');
        el.removeAttribute('aria-invalid');
        if (key === 'apiCostStatus' && el.value !== 'amount') {
          S.ocr.apiCostAmount = '';
          S.ocr.apiCostPeriod = 'once';
        }
        save();
        if (key === 'ocrAnnualFteCost') {
          updateFteSummaryCard(el.closest('.benefit-section') || view);
        } else if (key === 'apiCostStatus' || key === 'apiCostPeriod') {
          if (key === 'apiCostStatus') render();
          else updateOcrStatus();
        }
        renderSidebarOutline(N[current()]);
      });
    });
    $$('[data-doc-b1-optout]', view).forEach(el => el.addEventListener('change', () => {
      const docIdx = +el.dataset.docB1Optout;
      const listKind = el.dataset.docList || 'doc';
      const list = listKind === 'expNew' ? S.ocr.newDocuments : S.ocr.docs;
      const doc = list?.[docIdx];
      if (!doc) return;
      doc.noBranchB1 = el.checked;
      if (doc.noBranchB1) {
        doc.transferAB1 = '無';
        doc.storageB1 = '無';
      } else {
        if (doc.transferAB1 === '無') doc.transferAB1 = '';
        if (doc.storageB1 === '無') doc.storageB1 = '';
      }
      save();
      render();
    }));
    $$('[data-exp-doc]', view).forEach(el => {
      const evt = (el.tagName === 'SELECT' || el.type === 'radio') ? 'change' : 'input';
      el.addEventListener(evt, () => {
        const docs = el.dataset.expDoc === 'previous' ? S.ocr.previousDocuments : S.ocr.newDocuments;
        const doc = docs[+el.dataset.expIndex];
        if (doc && el.dataset.expKey) {
          const target = el.dataset.expField === undefined ? doc : doc.fieldItems[+el.dataset.expField];
          if (target) {
            target[el.dataset.expKey] = el.value;
            el.classList.remove('invalid');
            save();
            renderSidebarOutline(N[current()]);
          }
          if (el.dataset.expKey === 'change') render();
        }
      });
    });
    $$('[data-doc-custom]', view).forEach(el => {
      el.addEventListener('input', () => {
        const docIdx = +el.dataset.docCustom;
        const listKind = el.dataset.docList || 'doc';
        const dk = el.dataset.dkCustom;
        const list = listKind === 'expNew' ? S.ocr.newDocuments : S.ocr.docs;
        if (!list || !list[docIdx]) return;
        list[docIdx][dk] = el.value;
        syncDocLegacySystems(list[docIdx]);
        save();
        updateOcrStatus();
        el.classList.remove('invalid');
        updateOcrGuidedStepDom(el.closest('.ocr-systems-panel'), list[docIdx]);
      });
    });
    $$('[data-doc]', view).forEach(el => {
      el.addEventListener((el.tagName === 'SELECT' || el.type === 'radio') ? 'change' : 'input', () => {
        const docIdx = +el.dataset.doc;
        const listKind = el.dataset.docList || 'doc';
        const list = listKind === 'expNew' ? S.ocr.newDocuments : S.ocr.docs;
        const dk = el.dataset.dk || el.dataset.docField;
        if (!list || !list[docIdx] || !dk) return;
        if (el.dataset.transferSelect === '1') {
          const customInp = el.parentElement?.querySelector(`[data-dk-custom="${dk}"]`);
          if (el.value === '__other__') {
            if (customInp) {
              customInp.hidden = false;
              customInp.focus();
              list[docIdx][dk] = customInp.value;
            } else {
              list[docIdx][dk] = '';
            }
          } else {
            if (customInp) { customInp.hidden = true; customInp.value = ''; }
            list[docIdx][dk] = el.value;
          }
        } else {
          list[docIdx][dk] = el.value;
        }
        syncDocLegacySystems(list[docIdx]);
        const isScreeningToggle = listKind === 'doc' && ['isOcr', 'printed', 'clear'].includes(dk);
        if (isScreeningToggle) {
          ensureOcrFlowGroups(S.ocr);
          syncFlowGroupsToDocs();
          save();
          render();
          return;
        }
        save();
        updateOcrStatus();
        el.classList.remove('invalid');
        el.removeAttribute('aria-invalid');
        if (['sourceA', 'storageB2', 'storageD', 'storageB1', 'transferAB2', 'transferAB1', 'transferB2C', 'transferCD'].includes(dk)) {
          updateOcrGuidedStepDom(el.closest('.ocr-systems-panel'), list[docIdx]);
        }
        if (dk === 'name') {
          const tEl = $(listKind === 'expNew' ? `#ocr-expnew-doc-title-${docIdx}` : `#ocr-doc-title-${docIdx}`);
          if (tEl) tEl.textContent = el.value.trim() || '(尚未填寫文件名稱)';
        } else if (dk === 'volume') {
          const vEl = $(listKind === 'expNew' ? `#ocr-expnew-doc-vol-${docIdx}` : `#ocr-doc-vol-${docIdx}`);
          if (vEl) {
            if (el.value.trim()) {
              vEl.textContent = `${el.value.trim()} 件/月`;
              vEl.hidden = false;
            } else {
              vEl.hidden = true;
            }
          }
        }
      });
    });
    $$('[data-deldoc]', view).forEach(el => el.addEventListener('click', () => {
      const delIdx = +el.dataset.deldoc;
      const snapOcr = JSON.parse(JSON.stringify(S.ocr));
      const docName = (S.ocr.docs[delIdx]?.name || '').trim();
      S.ocr.docs.splice(delIdx, 1);
      if (Array.isArray(S.ocr.flowGroups)) {
        S.ocr.flowGroups.forEach(g => {
          g.docIndices = (g.docIndices || []).filter(di => di !== delIdx).map(di => (di > delIdx ? di - 1 : di));
        });
      }
      ensureOcrFlowGroups(S.ocr);
      syncFlowGroupsToDocs();
      save(); render();
      showUndoToast(docName ? `已移除文件「${docName.slice(0, 14)}」` : `已移除第 ${delIdx + 1} 項文件`, () => {
        S.ocr = snapOcr;
        save(); render();
      });
    }));
    $$('[data-fkey]', view).forEach(el => {
      const evt = el.tagName === 'SELECT' ? 'change' : 'input';
      el.addEventListener(evt, () => {
        const docIdx = +el.dataset.docIdx;
        const fIdx = +el.dataset.fidx;
        const fKey = el.dataset.fkey;
        const kind = el.dataset.fieldKind || 'doc';
        const doc = kind === 'doc' ? S.ocr.docs[docIdx] : (kind === 'expNew' ? S.ocr.newDocuments[docIdx] : S.ocr.previousDocuments[docIdx]);
        if (doc?.targetFields?.[fIdx]) {
          doc.targetFields[fIdx][fKey] = el.value;
          if (fKey === 'hasPii' && el.value !== '有') doc.targetFields[fIdx].maskedContent = '';
          save();
          if (fKey === 'hasPii') render();
        }
      });
    });
    $$('[data-ocr-layout-upload]', view).forEach(el => el.addEventListener('change', async () => {
      const file = el.files?.[0];
      const docIdx = +el.dataset.ocrLayoutUpload;
      const kind = el.dataset.layoutKind || 'doc';
      el.value = '';
      if (file) await addOcrLayoutImage(docIdx, file, kind);
    }));
    updateOcrStatus();
  }

  function inferOutcomeFromHistory() {
    if (S._pendingOutcome && N[S._pendingOutcome]) return S._pendingOutcome;
    if (S.history.includes('ocr')) return 'out_ocr_fast';
    if (S.history.includes('km_benefit')) {
      return (derived().kmSourcePrivate === '是' || (S.history.includes('km3') && S.choices.km3 === 'restricted'))
        ? 'out_km_interview'
        : 'out_km2g';
    }
    if (S.history.includes('meta_info') || S.history.includes('wwwww')) return 'out_propose';
    return 'triage';
  }

  function onNext(id, node) {
    if (id === 'start') {
      const pNameCheck = validateProjectNameValue(S.form.projectName);
      if (!pNameCheck.ok) {
        const pEl = $('[data-field="projectName"]');
        if (pEl) {
          pEl.classList.add('invalid');
          $('.err', pEl)?.remove();
          pEl.insertAdjacentHTML('beforeend', `<div class="err">${esc(pNameCheck.message)}</div>`);
          pEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
          $('[data-k="projectName"]', pEl)?.focus?.();
        }
        return toast(pNameCheck.message);
      }
      const reqs = [
        { key: 'division', label: '提案所屬總處' },
        { key: 'dept', label: '提案處部' },
        { key: 'section', label: '提案科別' },
        { key: 'name', label: '提案窗口姓名' },
        { key: 'ext', label: '電話／分機' }
      ];
      if (!validateFields(reqs.map(r => Object.assign({ required: true }, r)))) return;

      if (!['yes', 'all', 'no'].includes(S.form.useSameUnit)) {
        const uEl = $('[data-field="useSameUnit"]');
        if (uEl) {
          uEl.classList.add('invalid');
          $('.err', uEl)?.remove();
          uEl.insertAdjacentHTML('beforeend', '<div class="err">請選擇這個 AI 工具會給誰使用</div>');
          uEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
        }
        return toast('請先選擇使用單位設定');
      }

      if (S.form.useSameUnit === 'no') {
        let firstInvalid = null;
        if (!S.form.useUnits || !S.form.useUnits.length) {
          S.form.useUnits = [blankUseUnit()];
        }
        $$('#diffUnitBox .err').forEach(e => e.remove());
        $$('[data-use-unit][data-uuk]').forEach(inp => {
          inp.classList.remove('invalid');
          inp.removeAttribute('aria-invalid');
        });

        let hasError = false;
        S.form.useUnits.forEach((u, i) => {
          ['division', 'dept', 'testerName'].forEach(k => {
            if (!String(u[k] || '').trim()) {
              hasError = true;
              const input = $(`[data-use-unit="${i}"][data-uuk="${k}"]`);
              if (input) {
                input.classList.add('invalid');
                input.setAttribute('aria-invalid', 'true');
                const fieldWrap = input.closest('.field');
                if (fieldWrap && !$('.err', fieldWrap)) {
                  fieldWrap.insertAdjacentHTML('beforeend', '<div class="err">此欄位為必填</div>');
                }
                firstInvalid = firstInvalid || input;
              }
            }
          });
        });

        if (hasError) {
          firstInvalid?.scrollIntoView({ behavior: 'smooth', block: 'center' });
          firstInvalid?.focus();
          return toast('請完整填寫跨單位提案之使用單位(已紅框標記)');
        }
      }
      go(inferOutcomeFromHistory());
    } else if (id === 'scenario') {
      const selected = Array.isArray(S.choices.scenario)
        ? S.choices.scenario
        : (S.choices.scenario ? [S.choices.scenario] : []);
      if (!selected.length) return toast('請先點選至少一個 AI 應用場景');

      const prevScenarioKey = S._activeScenarioKey || '';
      const curScenarioKey = formatScenarioKey(selected);
      const isScenarioChanged = prevScenarioKey && prevScenarioKey !== curScenarioKey;
      if (isScenarioChanged) {
        if (hasScenarioSpecificContent()) {
          const ok = confirm('偵測到您已填寫需求相關資料(包括使用者角色、流程步驟、效益試算、質化效益說明等)。\n\n系統將為您自動安全暫存先前填寫的內容(基本資料亦會保留)，日後若切回該場景可自動還原。\n\n請問是否確定切換？');
          if (!ok) {
            if (prevScenarioKey) {
              S.choices.scenario = prevScenarioKey.split(',').filter(Boolean);
              save();
              render();
            }
            return;
          }
        }
        clearPreviousScenario(prevScenarioKey);
        const restored = restoreScenarioDraft(curScenarioKey);
        if (restored) toast('已切換 AI 場景，並已為您完整還原先前填寫內容！');
        else toast('已切換 AI 場景，先前內容已安全暫存，基本資料已保留');
      }
      S._activeScenarioKey = curScenarioKey;
      save();

      if (selected.length === 1) {
        const opt = node.options.find(o => o.id === selected[0]);
        if (!opt) return toast('無效的場景選項');
        go(opt.next);
      } else {
        // 複選多個場景：依行內規範進入一般需求說明書流程
        go('wwwww');
      }
    } else if (id === 'km_benefit') {
      if (!S.form.kmInterface) {
        S.form.kmInterface = 'KM 知識檢索平台';
      }
      if (!kmDocumentsValid()) {
        const allowed = new Set(selectedKmSources().map(source => source.id));
        let first = null;
        let hasBadWebUrl = false;
        S.kmDocuments.forEach((row, i) => {
          const isWeb = row.source === 'external_web';
          const rawCnt = String(row.count ?? '').trim();
          const countInvalid = isWeb
            ? (Boolean(rawCnt) && (!Number.isInteger(Number(rawCnt)) || Number(rawCnt) <= 0))
            : (!Number.isInteger(Number(rawCnt)) || Number(rawCnt) <= 0);
          const rawLoc = String(row.location || '').trim();
          const locInvalid = isWeb ? !isValidExternalUrl(rawLoc) : !rawLoc;
          if (isWeb && locInvalid) hasBadWebUrl = true;
          const invalid = {
            name: !String(row.name || '').trim(),
            source: !allowed.has(row.source),
            location: locInvalid,
            count: countInvalid,
            owner: row.source === 'dept_private' && !String(row.owner || '').trim(),
            audience: row.source === 'dept_private' && !String(row.audience || '').trim(),
            frequency: row.source === 'dept_private' && !String(row.frequency || '').trim()
          };
          Object.entries(invalid).forEach(([key, missing]) => {
            const input = $(`[data-km-doc="${i}"][data-km-doc-key="${key}"]`);
            if (missing && input) { input.classList.add('invalid'); first = first || input; }
          });
        });
        first?.scrollIntoView({ behavior: 'smooth', block: 'center' });
        first?.focus();
        const hasPrivateDoc = S.kmDocuments.some(r => r.source === 'dept_private');
        const hasWebDoc = S.kmDocuments.some(r => r.source === 'external_web');
        return toast(hasBadWebUrl
          ? '請填寫正確的外部網站網址(須以 http:// 或 https:// 開頭，例：https://example.com)'
          : (hasPrivateDoc
            ? '請完整填寫每筆檢索文件；處部內部資料另須填寫文件管理者、誰可以看到這份資料與更新頻率'
            : (hasWebDoc
              ? '請完整填寫每筆檢索文件(名稱、資料來源、存放位置／網站網址；行內文件須填預估份數)'
              : '請完整填寫每筆檢索文件(文件名稱、資料來源、存放位置與預估份數)')));
      }
      if (!validateUserRows()) return;
      if (!validateBenefitRows()) return;
      S._pendingOutcome = (derived().kmSourcePrivate === '是' || (S.history.includes('km3') && S.choices.km3 === 'restricted'))
        ? 'out_km_interview'
        : 'out_km2g';
      go('start');
    } else if (node.type === 'form') {
      if (validateFields(node.fields) && (id !== 'meta_info' || validateResourceRows())) {
        if (id === 'meta_info') {
          S._pendingOutcome = 'out_propose';
          go('start');
        } else {
          go(node.next);
        }
      }
    } else if (node.type === 'multi_choice') {
      const selected = Array.isArray(S.choices[id]) ? S.choices[id] : [];
      if (!selected.length) return toast('請至少選擇一個資料來源');
      if (id === 'km_sources' && selected.includes('other') && !String(S.form.kmOtherSource || '').trim()) {
        $('#kmOtherSource')?.focus();
        return toast('請填寫其他資料來源名稱');
      }
      const route = (node.routes || []).find(r => r.includes && selected.includes(r.includes)) ||
        (node.routes || []).find(r => r.default);
      if (!route) return toast('尚未設定對應的處理流程');
      go(route.next);
    } else if (node.type === 'ocr') {
      if (!S.ocr.isExpansion) return toast('請先選擇是否為舊案擴充');
      if (S.ocr.isExpansion === '是') {
        if (!validateOcrExpansionFields()) return;
        if (S.ocr.hasNewFte === '是') {
          if (!validateUserRows()) return;
          if (!validateBenefitRows($('#ocrExpansionFields'), { requireQuantitative: true })) return;
        }
        if (needsOcrVerifyStep()) {
          return go('ocr_verify');
        }
        if (!S.ocr.sampleAck) {
          const wrap = $('#ocrSampleAckWrap');
          if (wrap) {
            wrap.classList.add('invalid');
            wrap.scrollIntoView({ behavior: 'smooth', block: 'center' });
          }
          return toast('請先勾選「送件前必勾確認」');
        }
        S._pendingOutcome = 'out_ocr_fast';
        return go('start');
      }
      syncFlowGroupsToDocs();
      if (!validateOcrDocs()) return;
      const e = ocrEval();
      if (!e.ocrDocs.length) return go('out_not_ocr');
      if (e.qualifiedCount === 0) {
        $('#ocrSummary')?.scrollIntoView({ behavior: 'smooth', block: 'center' });
        return toast('目前無「技術符合」之文件辨識項目，請改善文件品質或改填「一般需求申請表」');
      }
      if (!validateUserRows()) return;
      if (!validateBenefitRows($('#v3-ocr-benefit'), { requireQuantitative: true })) return;
      go('ocr_verify');
    } else if (node.type === 'ocr_verify') {
      if (!validateOcrVerify()) return;
      if (!S.ocr.sampleAck) {
        const wrap = $('#ocrSampleAckWrap');
        if (wrap) {
          wrap.classList.add('invalid');
          wrap.scrollIntoView({ behavior: 'smooth', block: 'center' });
        }
        return toast('請先勾選「送件前必勾確認」(5 份／30 份樣本規範)');
      }
      S._pendingOutcome = 'out_ocr_fast';
      go('start');
    } else if (node.type === 'wwwww') {
      const e = wEval();
      const gate = $('#wGate');
      if (e.complete) {
        if (gate) { gate.hidden = true; gate.innerHTML = ''; }
        if (!validateUserRows()) return;
        if (!validateBenefitRows()) return;
        const metaReqFields = (N.meta_info?.fields || []).filter(f => f.required);
        if (!validateFields(metaReqFields)) return;
        if (!validateResourceRows()) return;
        S._pendingOutcome = 'out_propose';
        return go('start');
      }
      const missingCount = e.secs.filter(sec => sec.status !== 'ok')
        .reduce((count, sec) => count + sec.missing.length, 0);
      const missingList = e.secs.filter(sec => sec.status !== 'ok')
        .flatMap(sec => (sec.missing || []).map(m => `<li><a href="#" class="gate-missing-link" data-scroll-sec="${sec.key}">${esc(m)}</a></li>`)).join('');
      gate.innerHTML = `<details class="notice warn nav-gate-details" open><summary class="nav-gate-summary">⚠ 上方還有 ${missingCount} 個資訊尚未填寫完整(點擊項目快速補齊)</summary><ul class="nav-gate-list">${missingList}</ul></details>`;
      gate.hidden = false;
    }
  }

  function fteFillUsers() {
    const tot = totalUserFte();
    const stu = hasMentorScenario(S) ? mentorStudentBenefit(S) : null;
    if (!tot.validRows && !stu?.isValid) return toast('請先在效益評估中填寫至少一項完整的時間估算');
    const text = buildStructuredBenefitText();

    S.form.benefit = text;
    save();
    const ta = $('[data-k="benefit"]');
    if (ta) ta.value = text;
    if (current() === 'wwwww') updateW();
    toast('已依標準格式帶入效益說明！');
  }

  /* ================= PPTX 簡報產生核心（已抽離至 js/pptx_export.js） ================= */
  const {
    getNormalizedBenefitSummary,
    buildSlide2LeftSummary,
    validateStateBeforePptxExport,
    generatePptxBlob,
    downloadPptx
  } = window.FAPGT_MODS.createPptxExport({
    F, N, getState: () => S, xmlEscape, fmtN, blankOcrField, getImage, blobDataUrl,
    isBranchEnabled, computeWorkflowPainMap, flattenWorkflowSteps, current, derived,
    MAX_OCR_DOC_VOL, MAX_OCR_PAGES, MAX_FTE_UNIT_COST, MAX_API_COST, MAX_PRIOR_FTE,
    isStrictPositiveIntStr, isFiniteNonNeg, isFinitePositive,
    benefitCalc, benefitPptRowTexts, totalUserFte,
    ocrDocUnitCost, totalOcrCost, ocrCostCoverageText,
    totalExternalSystemCost, totalMonthlyCases, ocrApiCostSummaryText,
    fteImpactText, docPass, kmSourceLabel, kmDocumentsValid,
    systemSummaryText, piiSummaryText, ocrExpansionFteText, toast,
    isSysNeededValue, isSysNoneValue, isPiiYesValue, isPiiNoValue,
    hasMentorScenario, isMentorExclusive, mentorStudentBenefit, mentorEval, MENTOR_MATERIAL_OPTIONS
  });

  /* ================= 匯出摘要與草稿打包共用函式 ================= */
  function computeExportSummary() {
    const id = current();
    const node = id ? N[id] : null;
    const d = derived();
    const isOcr = Boolean((node && node.kind === 'FAST_OCR') || S.history.includes('ocr'));
    const ben = getNormalizedBenefitSummary(isOcr);
    const tot = totalUserFte();
    const isMentor = hasMentorScenario(S);
    const stu = isMentor ? mentorStudentBenefit(S) : null;
    const ocrCost = isOcr ? totalOcrCost() : null;
    const fm = S.form || {};
    const unit = [fm.division, fm.dept, fm.section].filter(Boolean).join(' / ');
    const contact = [fm.name, fm.ext].filter(Boolean).join(' ');
    const instructorYearly = tot.validRows ? tot.totalYearly : 0;
    const instructorFte = tot.validRows ? tot.totalFte : 0;
    const studentYearly = (isMentor && stu?.isValid) ? stu.yearlyHours : 0;
    const studentFte = (isMentor && stu?.isValid) ? stu.fte : 0;
    const yearlyHours = ben.noNewFte ? 0 : Math.round((instructorYearly + studentYearly) * 10) / 10;
    const fte = ben.noNewFte ? 0 : Math.round((instructorFte + studentFte) * 100) / 100;
    const unitCostRaw = isOcr ? (S.ocr?.ocrAnnualFteCost ?? fm.annualFteCost) : fm.annualFteCost;
    const unitCost = isFinitePositive(unitCostRaw, MAX_FTE_UNIT_COST) ? Number(unitCostRaw) : 0;
    const annualSavingAmt = (!ben.noNewFte && unitCost > 0 && fte > 0) ? Math.round(fte * unitCost) : 0;
    return {
      appVersion: F.meta?.version || '',
      exportedAt: new Date().toISOString(),
      projectName: fm.projectName || '',
      division: fm.division || '',
      dept: fm.dept || '',
      section: fm.section || '',
      unit,
      contactName: fm.name || '',
      contactExt: fm.ext || '',
      contact,
      scenario: d.scenario || (isOcr ? 'OCR 文件辨識' : ''),
      outcomeId: id || '',
      outcomeTitle: node?.title || '',
      outcomeKind: node?.kind || '',
      route: d.route || '',
      yearlyHours,
      fte,
      annualSavingAmt,
      benefitText: ben.webSummaryText || (fm.benefit || ''),
      isOcr,
      ocrIsExpansion: isOcr ? (S.ocr?.isExpansion || '否') : '',
      ocrQualifiedCount: ocrCost ? ocrCost.qualifiedCount : 0,
      ocrExcludedCount: ocrCost ? ocrCost.excludedCount : 0,
      ocrMonthlyCost: ocrCost ? Math.round(ocrCost.monthly) : 0,
      ocrYearlyCost: ocrCost ? Math.round(ocrCost.yearly) : 0,
      ocrApiCost: isOcr ? ocrApiCostSummaryText() : '',
      updatedAt: S.updatedAt || ''
    };
  }

  async function buildDraftExport(includeImages = true) {
    if (typeof syncWorkflowToState === 'function') syncWorkflowToState();
    const attachmentFiles = {};
    let missingImgCount = 0;
    if (includeImages) {
      const allImages = [
        ...(S.attachments || []).flatMap(item => item.images || []),
        ...(S.ocr?.docs || []).flatMap(d => d.layoutImages || []),
        ...(S.ocr?.newDocuments || []).flatMap(d => d.layoutImages || []),
        ...(S.ocr?.previousDocuments || []).flatMap(d => d.layoutImages || [])
      ];
      for (const img of allImages) {
        try {
          const blob = await getImage(img.id);
          if (!blob) { missingImgCount += 1; continue; }
          attachmentFiles[img.id] = await blobDataUrl(blob);
        } catch (imgErr) {
          console.warn('匯出草稿略過無法讀取的圖片：', img?.name, imgErr);
          missingImgCount += 1;
        }
      }
    }
    const payload = { ...S, _summary: computeExportSummary(), attachmentFiles };
    if (missingImgCount > 0) payload._missingImagesSkipped = missingImgCount;
    return payload;
  }

  function getSamplePresets() {
    if (typeof window.FAPGT_SAMPLES_FACTORY === 'function') {
      return window.FAPGT_SAMPLES_FACTORY({ blankBenefit, blankDoc, blankUseUnit });
    }
    return {};
  }

  /* ================= 工具列與彈窗 ================= */
  function doResetState() {
    clearTimeout(saveTimer);
    if (demoMode) {
      demoMode = false;
      document.dispatchEvent(new CustomEvent('fapgt:demo-exit'));
    }
    S = blankState();
    introMode = true;
    try { localStorage.removeItem(STORE_KEY); } catch (err) { console.warn('清除暫存資料失敗', err); }
    const modal = $('#resetModal');
    if (modal) modal.hidden = true;
    document.dispatchEvent(new CustomEvent('fapgt:reset'));
    render(true);
    toast('已清除草稿並重新開始');
  }
  function startNewProposalSafe() {
    if (window.FAPGT_DRAFTS && typeof window.FAPGT_DRAFTS.create === 'function') {
      const prevName = (S.form?.projectName || '').trim();
      const fresh = blankState();
      fresh.history = [F.start];
      window.FAPGT_DRAFTS.create(fresh);
      toast(prevName ? `已為您保留原案「${prevName}」於草稿匣，並開啟全新提案` : '已保留原草稿於草稿匣，並開啟全新提案');
    } else {
      confirmReset();
    }
  }
  function confirmReset() {
    const modal = $('#resetModal');
    if (modal) {
      const pName = (S.form.projectName || '').trim();
      const span = $('#resetModalProject');
      if (span) span.textContent = pName ? `(「${pName}」)` : '';
      modal.hidden = false;
      return;
    }
    if (!confirm('確定要清除所有暫存資料(含附件圖片)並重新開始填寫嗎？此動作無法復原。')) return;
    doResetState();
  }
  function fmtTime(iso) {
    if (!iso) return '';
    const t = new Date(iso);
    return `${t.getMonth() + 1}/${t.getDate()} ${String(t.getHours()).padStart(2, '0')}:${String(t.getMinutes()).padStart(2, '0')}`;
  }
  let toastTimer;
  function toast(msg) {
    const el = $('#toast'); el.textContent = msg; el.hidden = false;
    clearTimeout(toastTimer); toastTimer = setTimeout(() => { el.hidden = true; }, 2200);
  }

  /* ---------- v5.0.11：5 秒一鍵復原通知條（Undo Toast）與記憶上次聯絡資訊 ---------- */
  const LAST_CONTACT_KEY = 'fapgt_last_contact_v1';
  function loadLastContact() {
    try {
      const raw = localStorage.getItem(LAST_CONTACT_KEY);
      if (!raw) return null;
      const obj = JSON.parse(raw);
      if (!obj || typeof obj !== 'object') return null;
      const hasAny = ['division', 'dept', 'section', 'name', 'ext'].some(k => String(obj[k] || '').trim());
      return hasAny ? obj : null;
    } catch { return null; }
  }
  function saveLastContactFromForm() {
    if (document.body.classList.contains('is-demo-readonly')) return;
    const f = S.form || {};
    if (!(f.name || '').trim() && !(f.dept || '').trim()) return;
    try {
      localStorage.setItem(LAST_CONTACT_KEY, JSON.stringify({
        division: (f.division || '').trim(),
        dept: (f.dept || '').trim(),
        section: (f.section || '').trim(),
        name: (f.name || '').trim(),
        ext: (f.ext || '').trim()
      }));
    } catch {}
  }

  let undoTimer = null;
  let activeUndoFn = null;
  let undoPaused = false;
  function getOrCreateUndoBar() {
    let bar = document.getElementById('undoToastBar');
    if (bar) return bar;
    bar = document.createElement('div');
    bar.id = 'undoToastBar';
    bar.className = 'v5-undo-toast';
    bar.setAttribute('role', 'status');
    bar.setAttribute('aria-live', 'polite');
    bar.hidden = true;
    bar.innerHTML = `
      <span class="v5-undo-msg" id="undoToastMsg"></span>
      <button type="button" class="v5-undo-btn" id="undoToastBtn">復原</button>
      <button type="button" class="v5-undo-close" id="undoToastClose" aria-label="關閉復原通知" title="關閉 (Esc)">✕</button>
    `;
    bar.addEventListener('mouseenter', () => { undoPaused = true; clearTimeout(undoTimer); });
    bar.addEventListener('mouseleave', () => {
      undoPaused = false;
      if (activeUndoFn && !bar.hidden) {
        clearTimeout(undoTimer);
        undoTimer = setTimeout(dismissUndoToast, 2600);
      }
    });
    bar.addEventListener('focusin', () => { undoPaused = true; clearTimeout(undoTimer); });
    bar.addEventListener('focusout', () => {
      undoPaused = false;
      if (activeUndoFn && !bar.hidden) {
        clearTimeout(undoTimer);
        undoTimer = setTimeout(dismissUndoToast, 2600);
      }
    });
    bar.querySelector('#undoToastBtn').addEventListener('click', () => triggerActiveUndo());
    bar.querySelector('#undoToastClose').addEventListener('click', () => dismissUndoToast());
    document.body.appendChild(bar);
    return bar;
  }
  function dismissUndoToast() {
    clearTimeout(undoTimer);
    undoTimer = null;
    activeUndoFn = null;
    const bar = document.getElementById('undoToastBar');
    if (bar) bar.hidden = true;
  }
  function triggerActiveUndo() {
    const fn = activeUndoFn;
    dismissUndoToast();
    if (typeof fn === 'function') {
      fn();
      toast('已復原剛才移除的項目');
    }
  }
  function showUndoToast(msg, undoFn) {
    if (document.body.classList.contains('is-demo-readonly')) return;
    const bar = getOrCreateUndoBar();
    activeUndoFn = undoFn;
    undoPaused = false;
    const msgEl = bar.querySelector('#undoToastMsg');
    if (msgEl) msgEl.textContent = msg;
    bar.hidden = false;
    clearTimeout(undoTimer);
    undoTimer = setTimeout(() => {
      if (!undoPaused) dismissUndoToast();
    }, 5200);
  }
  function openFaq() {
    const dd = $('#draftsDrawer'); if (dd) dd.hidden = true;
    const sm = $('#showcaseModal'); if (sm) sm.hidden = true;
    $('#faqBody').innerHTML = F.faq.map(q => `<details class="faq"><summary>${esc(q[0])}</summary><p>${esc(q[1])}</p></details>`).join('');
    $('#faqDrawer').hidden = false;
  }

  function initChrome() {
    window.addEventListener('beforeunload', () => {
      if (!demoMode && saveTimer) saveNow();
    });
    let printClosedDetails = [];
    window.addEventListener('beforeprint', () => {
      printClosedDetails = $$('.result-page details.result-record:not([open])');
      printClosedDetails.forEach(detail => { detail.open = true; });
    });
    window.addEventListener('afterprint', () => {
      printClosedDetails.forEach(detail => { detail.open = false; });
      printClosedDetails = [];
    });
    const goBrandHome = () => { introMode = true; render(true); };
    $('#brandHome').addEventListener('click', goBrandHome);
    $('#brandHome').addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        goBrandHome();
      }
    });
    document.addEventListener('click', e => {
      const btn = e.target.closest('[data-act="v3-scroll-to"]');
      if (!btn) return;
      const targetId = btn.dataset.target;
      if (current() === 'wwwww' && (S._wLayoutMode || 'flow') === 'flow' && targetId === 'v3-sec-3') {
        e.preventDefault();
        if (typeof window._fapgtJumpFlowMissing === 'function') window._fapgtJumpFlowMissing(targetId);
        return;
      }
      const targetEl = targetId ? document.getElementById(targetId) : null;
      if (targetEl) {
        e.preventDefault();
        ensureWorkflowStageExpanded(targetEl);
        const rect = targetEl.getBoundingClientRect();
        const top = Math.max(0, window.scrollY + rect.top - 72);
        window.scrollTo({ top, behavior: 'smooth' });
      }
    });
    function handleStepperNavigation(targetStage) {
      const outcomeStage = Math.max(0, (F.stages || []).length - 1);
      let targetIdx = -1;
      for (let i = S.history.length - 1; i >= 0; i--) {
        const h = S.history[i];
        const hStage = N[h] ? (N[h].type === 'outcome' ? outcomeStage : N[h].stage) : -1;
        if (hStage === targetStage) {
          targetIdx = i;
          break;
        }
      }
      if (targetIdx !== -1) {
        introMode = false;
        S.history = S.history.slice(0, targetIdx + 1);
        save();
        render(true);
      }
    }

    document.addEventListener('click', (e) => {
      const jumpBtn = e.target.closest('[data-act="v5-jump-missing"]');
      if (!jumpBtn) return;
      e.preventDefault();
      const flowSec = jumpBtn.dataset.flowSec;
      const sel = jumpBtn.dataset.selector;
      if (current() === 'wwwww' && !isMentorExclusive() && (S._wLayoutMode || 'flow') === 'flow' && flowSec && ['who', 'what', 'when', 'where', 'thing'].includes(flowSec)) {
        if (typeof window._fapgtJumpFlowMissing === 'function') {
          window._fapgtJumpFlowMissing(flowSec);
          return;
        }
      }
      const targetEl = sel ? document.querySelector(sel) : null;
      if (targetEl) {
        ensureWorkflowStageExpanded(targetEl);
        targetEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
        const focusEl = targetEl.matches('input,textarea,select')
          ? targetEl
          : targetEl.querySelector('input:not([type=hidden]):not([disabled]), textarea:not([disabled]), select:not([disabled])');
        if (focusEl) {
          focusEl.focus();
          const flashTarget = (focusEl.type === 'radio' || focusEl.type === 'checkbox') ? targetEl : focusEl;
          flashTarget.classList.add('flash-attention');
          setTimeout(() => flashTarget.classList.remove('flash-attention'), 1500);
        } else {
          targetEl.classList.add('flash-attention');
          setTimeout(() => targetEl.classList.remove('flash-attention'), 1500);
        }
      }
    });

    $('#stepper').addEventListener('click', (e) => {
      const li = e.target.closest('li.is-clickable');
      if (!li) return;
      handleStepperNavigation(Number(li.dataset.stage));
    });

    $('#stepper').addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ' ') {
        const li = e.target.closest('li.is-clickable');
        if (!li) return;
        e.preventDefault();
        handleStepperNavigation(Number(li.dataset.stage));
      }
    });
    $('#btnFaq').addEventListener('click', openFaq);
    $('#btnFeedback')?.addEventListener('click', () => {
      $('#faqDrawer').hidden = true;
      openFeedbackModal();
    });
    document.addEventListener('click', (e) => {
      if (e.target.closest('[data-close]')) $('#faqDrawer').hidden = true;
      if (e.target.closest('[data-reset-close]')) {
        const m = $('#resetModal');
        if (m) m.hidden = true;
      }
      if (e.target.closest('[data-feedback-close]')) {
        const fm = $('#feedbackModal');
        if (fm) fm.hidden = true;
      }
      if (e.target.closest('[data-ocr-excel-close]')) {
        const om = $('#ocrExcelModal');
        if (om && om.open) om.close();
        clearPendingOcrExcelData();
      }
      if (e.target.closest('#btnTriggerOcrExcel') || e.target.closest('#btnTriggerOcrExcelExpansion')) {
        $('#ocrExcelImportInput')?.click();
      }
      if (e.target.closest('#side [data-act="faq"]')) { e.preventDefault(); openFaq(); }
    });
    const ocrExcelDialog = $('#ocrExcelModal');
    if (ocrExcelDialog) {
      ocrExcelDialog.addEventListener('close', () => { clearPendingOcrExcelData(); });
      if (!('closedBy' in HTMLDialogElement.prototype)) {
        let pressedOutside = false;
        const outside = (ev) => {
          const r = ocrExcelDialog.getBoundingClientRect();
          return ev.clientX < r.left || ev.clientX > r.right || ev.clientY < r.top || ev.clientY > r.bottom;
        };
        ocrExcelDialog.addEventListener('pointerdown', (ev) => { pressedOutside = outside(ev); });
        ocrExcelDialog.addEventListener('pointerup', (ev) => { if (pressedOutside && outside(ev)) ocrExcelDialog.close(); });
      }
    }
    document.addEventListener('change', (e) => {
      if (e.target && e.target.id === 'ocrExcelImportInput') {
        const file = e.target.files?.[0];
        e.target.value = '';
        if (file) handleOcrExcelFile(file);
      }
    });
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        $('#faqDrawer').hidden = true;
        const m = $('#resetModal');
        if (m) m.hidden = true;
        const fm = $('#feedbackModal');
        if (fm) fm.hidden = true;
      }
    });
    $('#btnNewProposal')?.addEventListener('click', () => {
      const dd = $('#draftsDrawer');
      if (dd) dd.hidden = true;
      startNewProposalSafe();
    });
    $('#btnReset').addEventListener('click', () => {
      const dd = $('#draftsDrawer');
      if (dd) dd.hidden = true;
      confirmReset();
    });
    $('#btnResetConfirm')?.addEventListener('click', doResetState);
    $('#btnResetExportFirst')?.addEventListener('click', () => {
      $('#btnExport')?.click();
    });
    $('#btnExport').addEventListener('click', async () => {
      try {
        syncWorkflowToState();
        save();
        const payload = await buildDraftExport(true);
        const skippedImgs = payload._missingImagesSkipped || 0;
        delete payload._missingImagesSkipped;
        const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        const cleanName = (S.form.projectName || S.form.dept || '未填單位').replace(/[\\/:*?"<>|]/g, '_');
        a.download = `AI專案提案導引草稿_${cleanName}.json`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 10000);
        toast(skippedImgs > 0
          ? `已匯出草稿(有 ${skippedImgs} 張暫存圖片無法讀取已略過，文字與流程資料均完整保留)`
          : '已匯出草稿(含附件圖片與統計摘要)');
      } catch (err) {
        console.error('匯出草稿失敗：', err);
        toast(err.message || '匯出草稿失敗');
      }
    });
    $('#fileImport').addEventListener('change', (e) => {
      const file = e.target.files[0]; if (!file) return;
      if (file.size === 0) {
        e.target.value = '';
        return toast('草稿檔案內容為空白(0 Byte)，請選擇正確的 .json 草稿檔');
      }
      if (file.size > 30 * 1024 * 1024) {
        e.target.value = '';
        return toast('草稿檔案超過 30 MB 上限，請確認檔案是否正確');
      }
      if (!/\.json$/i.test(file.name || '')) {
        e.target.value = '';
        return toast('草稿匯入僅支援系統匯出的 .json 檔案(若要批次匯入 OCR 文件請點選 OCR 頁面上的「上傳 Excel 批次寫入」)');
      }
      const r = new FileReader();
      r.onload = async () => {
        try {
          let data;
          try {
            data = JSON.parse(r.result);
          } catch (_jsonErr) {
            throw new Error('草稿檔案內容損毀或並非有效的 JSON 格式，請確認選擇的是系統匯出的草稿檔');
          }
          if (!data || typeof data !== 'object' || !Array.isArray(data.history)) {
            throw new Error('此 JSON 檔案缺少提案導引紀錄結構，無法作為草稿匯入');
          }
          const next = Object.assign(blankState(), data);
          normalizeAttachments(next, data);
          const files = data.attachmentFiles || {};
          const referencedImages = [
            ...(next.attachments || []).flatMap(item => item.images || []),
            ...(next.ocr?.docs || []).flatMap(d => d.layoutImages || []),
            ...(next.ocr?.newDocuments || []).flatMap(d => d.layoutImages || []),
            ...(next.ocr?.previousDocuments || []).flatMap(d => d.layoutImages || [])
          ];
          if (referencedImages.some(img => !files[img.id])) throw new Error('草稿缺少附件圖片資料，請重新匯出完整草稿');
          let importedImageBytes = 0;
          for (const img of referencedImages) {
            const contents = files[img.id];
            if (!/^data:image\/(png|jpeg);base64,/i.test(contents)) throw new Error('草稿內的附件圖片格式不正確(僅支援 PNG 或 JPG)');
            const blob = await (await fetch(contents)).blob();
            if (blob.size > IMAGE_LIMIT || !['image/png', 'image/jpeg'].includes(blob.type)) throw new Error('草稿內的附件圖片超過 5 MB 或格式不正確');
            importedImageBytes += blob.size;
            if (importedImageBytes > TOTAL_IMAGE_LIMIT) throw new Error('草稿內的附件圖片合計超過 20 MB 上限');
            await putImage(img.id, blob);
          }
          next.form = Object.assign(blankState().form, data.form || {});
          next.form.allBankStaff = Boolean(next.form.allBankStaff);
          if (!Array.isArray(next.form.useUnits) || !next.form.useUnits.length) {
            if (next.form.useDivision || next.form.useDept || next.form.useTesterName) {
              next.form.useUnits = [{ division: next.form.useDivision || '', dept: next.form.useDept || '', testerName: next.form.useTesterName || '' }];
            } else {
              next.form.useUnits = [blankUseUnit()];
            }
          }
          next.users = Array.isArray(data.users) && data.users.length
            ? data.users.map(user => Object.assign(blankUser(), user)) : [blankUser()];
          next.benefits = normalizeBenefits(data);
          next.ocr = normalizeOcrState(data.ocr, next.form, next.benefits);
          normalizeDataSources(next, data);
          normalizeResourceRows(next, data);
          normalizeKmDocuments(next, data);
          normalizeSituations(next, data);
          normalizeWorkflowSteps(next, data);
          syncWorkflowToState(next);
          next.mentor = Object.assign(blankMentor(), (data.mentor && typeof data.mentor === 'object') ? data.mentor : {});
          next.mentor.materialTypes = Array.isArray(next.mentor.materialTypes) ? next.mentor.materialTypes.map(x => String(x || '')) : [];
          if (!next.createdAt) next.createdAt = next.updatedAt || new Date().toISOString();
          next.scenarioDrafts = (data.scenarioDrafts && typeof data.scenarioDrafts === 'object') ? data.scenarioDrafts : {};
          next._activeScenarioKey = data._activeScenarioKey || formatScenarioKey(next.choices?.scenario);
          next.history = next.history.filter(h => N[h]);
          const dd = $('#draftsDrawer');
          if (dd) dd.hidden = true;
          if (window.FAPGT_DRAFTS && typeof window.FAPGT_DRAFTS.create === 'function') {
            window.FAPGT_DRAFTS.create(next);
          } else {
            if (demoMode && window.FAPGT_SHOWCASE?.exit) window.FAPGT_SHOWCASE.exit({ silent: true });
            S = next;
            save();
            render(true);
          }
          showImportSuccessModal(S);
        } catch (err) {
          const msg = String(err?.message || '');
          toast(/[\u4e00-\u9fff]/.test(msg) ? msg : '草稿檔案格式不正確，無法匯入');
        }
      };
      r.readAsText(file, 'utf-8');
      e.target.value = '';
    });

  function showImportSuccessModal(importedState) {
    const pName = importedState.form?.projectName || '未命名專案';
    const dept = importedState.form?.dept || '未填單位';
    const curId = importedState.history && importedState.history.length ? importedState.history[importedState.history.length - 1] : null;
    const stepTitle = curId && N[curId] ? (N[curId].title || '填寫進度') : '判斷是否適合 AI';
    const stepNum = curId && N[curId] ? visibleStep(N[curId]) : 1;
    const updateTime = importedState.updatedAt ? fmtTime(importedState.updatedAt) : '剛剛';

    const overlay = document.createElement('div');
    overlay.className = 'confirm-overlay';
    overlay.innerHTML = `
      <div class="confirm-modal" style="max-width:500px">
        <div style="display:flex;align-items:center;gap:10px;margin-bottom:12px">
          <h3 style="margin:0;font-size:18px;color:#0f172a">草稿匯入成功！</h3>
        </div>
        <p style="color:#334155;font-size:14px;line-height:1.6;margin-bottom:16px">
          系統已成功還原您的填寫紀錄：<br>
          • <b>專案名稱</b>：${esc(pName)}<br>
          • <b>所屬處部</b>：${esc(dept)}<br>
          • <b>前次儲存時間</b>：${esc(updateTime)}<br>
          • <b>先前進度位置</b>：STEP ${stepNum} - ${esc(stepTitle)}
        </p>
        <div class="confirm-modal-actions" style="justify-content:flex-end">
          <button type="button" class="btn btn-secondary" id="importModalRestart">從第 1 步開始檢視</button>
          <button type="button" class="btn btn-primary" id="importModalResume">前往上次進度(STEP ${stepNum}) ➔</button>
        </div>
      </div>
    `;
    document.body.appendChild(overlay);

    overlay.querySelector('#importModalResume').addEventListener('click', () => {
      overlay.remove();
      introMode = false;
      render(true);
      toast(`已回到上次填寫進度：STEP ${stepNum}`);
    });

    overlay.querySelector('#importModalRestart').addEventListener('click', () => {
      overlay.remove();
      introMode = false;
      S.history = [F.start];
      save();
      render(true);
      toast('已從第 1 步驟開始檢視');
    });
  }

    $('#footer').innerHTML = `${esc(F.meta.org)}｜${esc(F.meta.version)}`;  // FTE 基準只在效益試算區顯示
  }

  window.FLOW_GO = go;
  window.FLOW_RENDER = render;
  window.FLOW_GET_STATE = () => S;
  window.FLOW_SAVE = save;
  window.FLOW_IMPORT_BENEFITS = importWorkflowToBenefits;
  window.FLOW_DO_IMPORT_BENEFITS = doImportWorkflowToBenefits;
  window.FLOW_WORKFLOW_EVAL = workflowStepsEval;
  window.FLOW_BENEFIT_CALC = benefitCalc;
  window.FLOW_BUILD_BENEFIT_TEXT = buildStructuredBenefitText;
  window.FLOW_VALIDATE_BENEFITS = validateBenefitRows;
  window.FLOW_CLEAR_PREV_SCENARIO = clearPreviousScenario;
  window.FLOW_HAS_SCENARIO_CONTENT = hasScenarioSpecificContent;
  async function downloadBlankPptxTemplate() {
    const savedState = S;
    try {
      const blank = blankState();
      blank.history = ['triage', 'scenario', 'wwwww'];
      blank.form.projectName = '(請填寫專案名稱)';
      blank.form.division = '(請填寫處別)';
      blank.form.dept = '(請填寫部別)';
      blank.form.name = '(聯絡人)';
      blank.form.ext = '(分機)';
      blank.form.output = '(請填寫希望 AI 產出的成果格式與內容)';
      blank.form.channel = '(請填寫同仁操作入口或系統串接方式)';
      blank.users = [{ unit: '(執行單位)', role: '(執行角色)', count: '', task: '(負責作業內容)', freq: '', minutes: '', times: '' }];
      blank.workflowSteps = [
        Object.assign(blankWorkflowStep('both'), { name: '步驟 1(請填寫現行步驟)', action: '', pain: '', isAiAssisted: false }),
        Object.assign(blankWorkflowStep('both'), { name: '步驟 2(請填寫 AI 協助步驟)', action: '', pain: '(請填寫現行痛點)', isAiAssisted: true, aiHelp: '(請填寫希望 AI 如何協助)', manualWork: '(請填寫人員覆核方式)' }),
        Object.assign(blankWorkflowStep('both'), { name: '步驟 3(請填寫後續步驟)', action: '', pain: '', isAiAssisted: false })
      ];
      S = blank;
      await downloadPptx({ blankTemplate: true });
    } finally {
      S = savedState;
    }
  }

  let _pptxBusy = false;
  if (!window._fapgtPptxQuickBound) {
    window._fapgtPptxQuickBound = true;
    document.addEventListener('click', async (ev) => {
      const btn = ev.target.closest('[data-act="pptx-preview-draft"], [data-act="pptx-blank-template"]');
      if (!btn) return;
      ev.preventDefault();
      ev.stopPropagation();
      if (_pptxBusy) {
        toast('簡報正在產生中，請稍候...');
        return;
      }
      _pptxBusy = true;
      const origHtml = btn.innerHTML;
      btn.disabled = true;
      btn.textContent = '⏳ 產生中...';
      try {
        if (btn.dataset.act === 'pptx-preview-draft') {
          syncWorkflowToState();
          save();
          await downloadPptx({ draftPreview: true });
        } else {
          await downloadBlankPptxTemplate();
        }
      } finally {
        _pptxBusy = false;
        if (document.body.contains(btn)) {
          btn.disabled = false;
          btn.innerHTML = origHtml;
        }
      }
    });
  }

  window.FLOW_DOWNLOAD_PPTX = downloadPptx;
  window.FLOW_DOWNLOAD_BLANK_PPTX = downloadBlankPptxTemplate;
  window.FLOW_CURRENT = current;
  window.FAPGT_CORE = {
    STORE_KEY,
    FLOW: F,
    NODES: N,
    getState: () => S,
    setState(nextObj, opts = {}) {
      S = stateFromObject(nextObj);
      if (typeof opts.introMode === 'boolean') introMode = opts.introMode;
      if (!opts.noSave && !demoMode) saveNow();
      if (!opts.noRender) render(opts.scrollTop !== false);
      return S;
    },
    blankState,
    stateFromObject,
    save,
    saveNow,
    isDemoMode: () => demoMode,
    setDemoMode(flag) { demoMode = Boolean(flag); },
    getIntroMode: () => introMode,
    setIntroMode(flag) { introMode = Boolean(flag); },
    go,
    jumpToField(targetNodeId, selector) {
      if (!targetNodeId || !N[targetNodeId]) return;
      go(targetNodeId);
      if (!selector) return;
      requestAnimationFrame(() => {
        setTimeout(() => {
          const viewRoot = $('#view') || document;
          const isVisible = el => Boolean(el && !el.hidden && el.offsetParent !== null && getComputedStyle(el).visibility !== 'hidden');
          const sels = String(selector).split(',').map(s => s.trim()).filter(Boolean);
          const visibleContainers = [];
          for (const s of sels) {
            const cand = $(s, viewRoot) || $(s);
            if (isVisible(cand)) visibleContainers.push(cand);
          }
          const primary = visibleContainers[0] || $(selector, viewRoot) || $(selector);
          if (!primary) return;

          const fieldSel = 'input:not([type=hidden]):not([type=radio]):not([type=checkbox]):not([disabled]), textarea:not([disabled]), select:not([disabled])';
          let focusTarget = null;
          if (primary.matches('input, textarea, select') && isVisible(primary) && !primary.disabled) {
            focusTarget = primary;
          } else {
            const searchList = visibleContainers.length ? visibleContainers : [primary];
            const allVisibleFields = searchList.flatMap(c => Array.from(c.querySelectorAll(fieldSel)).filter(isVisible));
            const firstMissing = allVisibleFields.find(f => f.classList.contains('invalid') || !String(f.value || '').trim());
            focusTarget = firstMissing || allVisibleFields[0] || null;
          }

          const scrollEl = focusTarget || primary;
          const rect = scrollEl.getBoundingClientRect();
          const top = Math.max(0, window.scrollY + rect.top - 110);
          window.scrollTo({ top, behavior: 'smooth' });

          const flashEl = focusTarget || primary;
          flashEl.classList.remove('v3-jump-flash');
          void flashEl.offsetWidth;
          flashEl.classList.add('v3-jump-flash');
          setTimeout(() => flashEl.classList.remove('v3-jump-flash'), 1700);
          if (focusTarget) {
            focusTarget.focus({ preventScroll: true });
          }
        }, 90);
      });
    },
    back,
    current,
    render,
    derived,
    trail,
    resultRows,
    totalUserFte,
    totalOcrCost,
    ocrCostCoverageText,
    ocrApiCostSummaryText,
    getNormalizedBenefitSummary,
    buildSlide2LeftSummary,
    checkProjectNameDuplicate,
    validateStateBeforePptxExport,
    ocrDocCompletionInfo,
    ocrEval,
    ocrDocUnitCost,
    totalExternalSystemCost,
    selectedKmSourceLabels,
    kmSourceLabel,
    kmDocumentsValid,
    wEval,
    userRowsMissing,
    computeDraftCompletionRatio,
    hasMentorScenario,
    isMentorExclusive,
    mentorStudentBenefit,
    mentorEval,
    MENTOR_MATERIAL_OPTIONS,
    isSysNeededValue,
    isSysNoneValue,
    isPiiYesValue,
    isPiiNoValue,
    benefitPeriods,
    overallPeriods,
    validateProjectNameValue,
    getOcrVerifyIssues,
    flattenWorkflowSteps,
    isFinitePositive,
    MAX_FTE_UNIT_COST,
    fteStatusInfo,
    docPass,
    visibleStep,
    visiblePageId,
    getSamplePresets,
    computeExportSummary,
    buildDraftExport,
    generatePptxBlob,
    downloadPptx,
    toast,
    esc,
    fmtN,
    fmtTime,
    copyTextToClipboard,
    openMailtoDraft,
    getImage,
    putImage,
    removeImage
  };
  /* ================= 開發者測試模式（預設隱藏：?dev=1 / Ctrl+Shift+D / 連點 AI 圖示 5 下） ================= */
  function initDevTools() {
    const DEV_KEY = 'aiGuide.v21.devMode';
    const urlDev = new URLSearchParams(window.location.search).get('dev') === '1';
    let devOpen = urlDev || sessionStorage.getItem(DEV_KEY) === '1';

    const CLASSIC_PRESETS = getSamplePresets();
    const ALL_PRESETS = {};
    let devCasesMerged = false;
    function syncAllPresets() {
      Object.entries(CLASSIC_PRESETS).forEach(([k, p]) => {
        ALL_PRESETS[k] = { ...p, category: p.category || 'classic' };
      });
      if (!devCasesMerged && typeof window.FAPGT_DEV_CASES_FACTORY === 'function') {
        const extra = window.FAPGT_DEV_CASES_FACTORY({ blankBenefit, blankDoc, blankUseUnit });
        Object.entries(extra).forEach(([k, p]) => {
          ALL_PRESETS[k] = { ...p, category: p.category || 'gen' };
        });
        devCasesMerged = true;
      }
    }
    syncAllPresets();
    async function ensureDevCasesAndRender() {
      if (!devCasesMerged && typeof window.FAPGT_DEV_CASES_FACTORY !== 'function') {
        try {
          await loadScriptOnce('js/dev_cases.js', true);
          syncAllPresets();
          const oldBar = $('#devToolbar');
          if (oldBar) oldBar.remove();
        } catch (_) {}
      }
      renderDevBar();
    }

    const DEV_CATS = [
      { id: 'all', label: '全部案例' },
      { id: 'km', label: '📚 知識檢索 KM 2.0' },
      { id: 'ocr', label: '📄 OCR 文件辨識' },
      { id: 'gen', label: '✍️ 一般案：生成／翻譯／摘要' },
      { id: 'chk', label: '🔍 一般案：檢核／比對／自動化' },
      { id: 'classic', label: '⭐ 經典示範' }
    ];

    function applyPreset(key, goToResult, silentToast = false) {
      const preset = ALL_PRESETS[key];
      if (!preset) return false;
      const data = preset.build();
      S = blankState();
      Object.assign(S, data);
      S.form = Object.assign(blankState().form, data.form || {});
      S.form.allBankStaff = Boolean(S.form.allBankStaff);
      S.ocr = Object.assign(blankState().ocr, data.ocr || {});
      S.mentor = Object.assign(blankMentor(), (data.mentor && typeof data.mentor === 'object') ? data.mentor : {});
      S.mentor.materialTypes = Array.isArray(S.mentor.materialTypes) ? S.mentor.materialTypes.map(x => String(x || '')) : [];
      if (S.workflowSteps?.length || S.workflowEntryBranch) syncWorkflowToState();
      if (goToResult) {
        S.history = [...data.history, preset.resultNode];
      } else {
        const idx = data.history.indexOf(preset.editNode);
        S.history = idx >= 0 ? data.history.slice(0, idx + 1) : [preset.editNode];
      }
      introMode = false;
      save();
      render(true);
      if (!silentToast) {
        toast(`已載入測試範本：${preset.label}(${goToResult ? '直達結果頁' : '停在填寫頁'})`);
      }
      return true;
    }

    function buildCaseOptionsHtml(catId) {
      const entries = Object.entries(ALL_PRESETS);
      if (catId && catId !== 'all') {
        const list = entries.filter(([, p]) => p.category === catId);
        return list.map(([k, p]) => `<option value="${esc(k)}">${esc(p.label)}</option>`).join('');
      }
      return DEV_CATS.filter(c => c.id !== 'all').map(cat => {
        const list = entries.filter(([, p]) => p.category === cat.id);
        if (!list.length) return '';
        return `<optgroup label="${esc(cat.label)}(${list.length} 案)">${list.map(([k, p]) => `<option value="${esc(k)}">${esc(p.label)}</option>`).join('')}</optgroup>`;
      }).join('');
    }

    function renderDevBar() {
      let bar = $('#devToolbar');
      if (!devOpen) {
        bar?.remove();
        return;
      }
      if (!bar) {
        const totalCnt = Object.keys(ALL_PRESETS).length;
        const catOptions = DEV_CATS.map(cat => {
          const cnt = cat.id === 'all'
            ? totalCnt
            : Object.values(ALL_PRESETS).filter(p => p.category === cat.id).length;
          return `<option value="${cat.id}">${esc(cat.label)} (${cnt})</option>`;
        }).join('');

        bar = document.createElement('div');
        bar.id = 'devToolbar';
        bar.className = 'dev-toolbar';
        bar.innerHTML = `
          <div class="dev-toolbar-inner">
            <span class="dev-badge">DEV 測試模式</span>
            <select id="devCatSelect" class="dev-select" aria-label="案例分類">${catOptions}</select>
            <select id="devCaseSelect" class="dev-select dev-select-case" aria-label="選擇測試案例">${buildCaseOptionsHtml('all')}</select>
            <div class="dev-preset-group">
              <button type="button" class="dev-btn" id="devLoadEditBtn" title="載入案例並停在填寫頁">載入編輯頁</button>
              <button type="button" class="dev-btn" id="devLoadResultBtn" title="載入案例並直達結果頁">載入結果頁</button>
              <button type="button" class="dev-btn dev-btn-download" id="devDownloadPptBtn" title="自動載入此案例並立即下載範例 PPTX">⬇ 下載範例 PPT</button>
            </div>
            <select id="devJumpSelect" class="dev-select" aria-label="快速跳頁">
              <option value="">快速跳頁…</option>
              <option value="__intro">首頁</option>
              <option value="triage">1. 需求分流</option>
              <option value="scenario">2. AI 場景</option>
              <option value="km1">3. 知識檢索評估</option>
              <option value="km_benefit">3. 知識檢索文件與效益</option>
              <option value="ocr">3. OCR 快速驗測</option>
              <option value="ocr_verify">3. OCR 驗測欄位</option>
              <option value="wwwww">3. 一般需求 (As-Is/To-Be)</option>
              <option value="meta_info">3. 系統與個資檢核</option>
              <option value="start">4. 基本資料</option>
              <option value="out_propose">5. 結果：一般需求</option>
              <option value="out_ocr_fast">5. 結果：OCR 快速驗測</option>
              <option value="out_km2g">5. 結果：KM2.0 通用型</option>
              <option value="out_km_interview">5. 結果：KM2.0 專用型</option>
              <option value="out_faq">5. 結果：富幫手轉介</option>
            </select>
            <button type="button" class="dev-btn dev-close" id="devCloseBtn" title="關閉開發者測試列">✕ 關閉</button>
          </div>`;
        document.body.prepend(bar);

        const catSel = $('#devCatSelect', bar);
        const caseSel = $('#devCaseSelect', bar);

        catSel.addEventListener('change', () => {
          caseSel.innerHTML = buildCaseOptionsHtml(catSel.value);
        });
        $('#devLoadEditBtn', bar).addEventListener('click', () => {
          if (caseSel.value) applyPreset(caseSel.value, false);
        });
        $('#devLoadResultBtn', bar).addEventListener('click', () => {
          if (caseSel.value) applyPreset(caseSel.value, true);
        });
        $('#devDownloadPptBtn', bar).addEventListener('click', async () => {
          const key = caseSel.value;
          if (!key) return;
          if (applyPreset(key, true, true)) {
            await downloadPptx();
          }
        });
        $('#devJumpSelect', bar).addEventListener('change', e => {
          const target = e.target.value;
          e.target.value = '';
          if (!target) return;
          if (target === '__intro') {
            introMode = true;
            render(true);
            return;
          }
          if (N[target]) {
            introMode = false;
            if (!S.history.length) S.history = ['triage'];
            if (current() !== target) S.history.push(target);
            save();
            render(true);
          }
        });
        $('#devCloseBtn', bar).addEventListener('click', () => {
          devOpen = false;
          sessionStorage.removeItem(DEV_KEY);
          renderDevBar();
        });
      }
    }

    function toggleDev() {
      devOpen = !devOpen;
      if (devOpen) {
        sessionStorage.setItem(DEV_KEY, '1');
        ensureDevCasesAndRender();
      } else {
        sessionStorage.removeItem(DEV_KEY);
        renderDevBar();
      }
      toast(devOpen ? '已開啟 DEV 開發者測試模式(Ctrl+Shift+D 可切換)' : '已關閉 DEV 開發者測試模式');
    }

    document.addEventListener('keydown', e => {
      if (e.ctrlKey && e.shiftKey && (e.key === 'D' || e.key === 'd')) {
        e.preventDefault();
        toggleDev();
      }
    });

    let brandClicks = 0;
    let brandTimer = null;
    $('.brand-mark')?.addEventListener('click', e => {
      brandClicks++;
      clearTimeout(brandTimer);
      brandTimer = setTimeout(() => { brandClicks = 0; }, 2200);
      if (brandClicks >= 5) {
        e.stopPropagation();
        brandClicks = 0;
        toggleDev();
      }
    });

    if (devOpen) ensureDevCasesAndRender();
  }

  S.history = S.history.filter(h => N[h]);
  window.FAPGT_INTEGRATIONS?.initTelemetry?.(() => F.integrations?.telemetryBeaconUrl, F.meta?.version || '');
  window.FAPGT_INTEGRATIONS?.loadExistingProjects?.(F.integrations?.existingProjectsApiUrl);
  initChrome();
  initDevTools();
  render();
})();
