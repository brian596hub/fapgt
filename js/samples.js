/*
 * 範例案例資料（經典案例一鍵體驗 ＋ 開發者測試模式共用）
 * ------------------------------------------------------------
 * - 首頁「經典案例一鍵體驗」與 DEV 測試列都讀取這裡的資料。
 * - 想調整範例內容（例如換成更貼近現況的案例名稱、件數）時，只需修改本檔，不必動 app.js。
 * - showcase 欄位：有填寫的範例才會出現在首頁體驗卡片（order 決定排列順序）。
 */
window.FAPGT_SAMPLES_FACTORY = function (h) {
  const blankBenefit = h.blankBenefit;
  const blankDoc = h.blankDoc;
  const blankUseUnit = h.blankUseUnit;

  function makeBaseForm(projectName, useSameUnit = 'yes') {
    return {
      projectName,
      division: 'OOO總處',
      dept: 'OOO處',
      section: 'OO科',
      name: '王小明',
      ext: '02-2755-1399 #12345',
      email: '',
      useSameUnit,
      useUnits: useSameUnit === 'no'
        ? [{ division: '個人金融總處', dept: '個金徵審處', testerName: 'RM、ARM、放款經辦' }]
        : [blankUseUnit()],
      benefitFocus: 'both',
      benefit: '',
      hasSys: '架設或串接現有系統',
      hasPII: '有個資',
      hasBudget: '有預算',
      budgetInfo: '2026-AI-001',
      annualFteCost: '1000000',
      channel: '於行內 Web 平台使用，產出結果需匯入既有徵審系統',
      output: '自動產出結構化審查摘要與異常檢核清單（Excel／畫面呈現）'
    };
  }

  return {
    general: {
      label: '一般需求（完整版）',
      showcase: { order: 2, icon: '📝', title: '授信人員徵審報告生成', tag: '一般 AI 專案提案', desc: '提案重點：現行作業流程與 AI 協助環節、系統與個資評估，及效益估算。' },
      editNode: 'wwwww',
      resultNode: 'out_propose',
      build() {
        const fm = makeBaseForm('授信人員徵審報告生成', 'no');
        fm.benefit = '徵審報告撰寫與覆核作業：每月約 1,200 件，整體月工時由 400 小時縮短至 158 小時（月省 242 小時，約當 1.80 FTE）；同時降低跨文件比對疏漏風險，案件審查時效由 2 天縮短至 4 小時。';
        return {
          history: ['triage', 'scenario', 'wwwww', 'start'],
          _pendingOutcome: 'out_propose',
          _activeScenarioKey: 'gen,check',
          choices: { triage: 'ai', scenario: ['gen', 'check'] },
          form: fm,
          users: [
            { unit: '個金徵審處', role: '放款經辦', count: '18', task: '彙整財報與聯徵文件、初審資料', freq: '每日', minutes: '', times: '' },
            { unit: '個金徵審處', role: '審查主管', count: '5', task: '覆核徵審報告與風險異常項目', freq: '每日', minutes: '', times: '' }
          ],
          workflowSteps: [
            { id: 's1', name: '收件與資料整理', roles: ['放款經辦'], roleCustom: '', action: '下載客戶財報、聯徵與擔保品資料並逐份核對缺漏', pain: '文件頁數多達 50 頁以上，人工逐頁翻找極度耗時', frequency: '每日', system: '徵審系統', isAiAssisted: true, aiHelp: 'AI 自動抽取重點財務指標並標記缺漏文件', manualWork: '經辦確認缺件清單後通知補件' },
            { id: 's2', name: '撰寫徵審報告草稿', roles: ['放款經辦'], roleCustom: '', action: '依各項文件內容手動撰寫授信評估與風險說明', pain: '跨份文件交叉比對容易疏漏，撰寫格式不一', frequency: '每日', system: '徵審系統', isAiAssisted: true, aiHelp: '依銀行範本自動生成徵審報告初稿並附來源頁碼', manualWork: '經辦檢視並補充授信建議' },
            { id: 's3', name: '主管覆核簽核', roles: ['審查主管'], roleCustom: '', action: '審閱報告內容與異常項目後核決', pain: '覆核時需重翻原始文件確認數據是否正確', frequency: '每日', system: '簽核系統', isAiAssisted: false, aiHelp: '', manualWork: '主管依 AI 標註來源快速完成覆核' }
          ],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'overall', overallPeriod: 'month', task: '整體徵審報告撰寫與交叉比對作業', currentHours: '320', futureHours: '110' }),
            Object.assign(blankBenefit(), { calcMode: 'overall_pct', overallPeriod: 'month', task: '主管覆核查驗來源文件', currentHours: '80', savingPct: '40' })
          ],
          systems: [{ name: '個金徵審系統', status: '既有', devType: '外部廠商開發', vendor: '精誠資訊／企金系統科', devCost: '450000' }],
          piiItems: [{ type: '客戶姓名、身分證字號、財務資料', detail: '僅於行內封閉環境處理，不外傳至公有雲' }],
          dataSources: [{ name: '客戶財報與聯徵 PDF', format: 'PDF', location: '徵審系統文件庫', quantity: '約 1,200 份/月' }]
        };
      }
    },
    ocr_new: {
      label: 'OCR 快速驗測（新案）',
      showcase: { order: 1, icon: '📄', title: '信託作業人員謄本辨識', tag: 'OCR 文件辨識（快速驗測）', desc: '提案重點：辨識項目規格與內容、辨識資料輸入與結果輸出方式，及效益估算。' },
      editNode: 'ocr',
      resultNode: 'out_ocr_fast',
      build() {
        const fm = makeBaseForm('信託作業人員謄本辨識', 'yes');
        fm.route = '文件辨識 (快速驗測申請)';
        fm.ocrProposalType = '快速驗測';
        return {
          history: ['triage', 'scenario', 'ocr', 'start'],
          _pendingOutcome: 'out_ocr_fast',
          _activeScenarioKey: 'ocr',
          choices: { triage: 'ai', scenario: ['ocr'] },
          form: fm,
          users: [{ unit: '信託業務處', role: '信託作業經辦', count: '12', task: '登打紙本謄本欄位至核心系統', freq: '每日', minutes: '', times: '' }],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'total', totalPeriod: 'month', task: '土地與建物謄本欄位登打與覆核', totalVolume: '900', currentMinutes: '18', futureMinutes: '4' })
          ],
          ocr: {
            isExpansion: '否',
            expansionMode: 'self',
            sourceOwnerUnit: '',
            apiCostStatus: 'amount',
            apiCostAmount: '250000',
            ocrAnnualFteCost: '1000000',
            sampleAck: true,
            docs: [
              {
                name: '土地登記謄本',
                sourceA: '臨櫃收件掃描',
                noBranchB1: true,
                transferAB1: '無',
                storageB1: '無',
                transferAB2: '系統自動拋轉',
                storageB2: '行內影像歸檔庫',
                entrySystem: '信託核心系統',
                hasTempStorage: false,
                tempStorage: '',
                transferB2C: 'API 即時串接',
                transferCD: 'API 即時串接',
                storageD: '信託核心系統',
                inputSystem: '臨櫃收件掃描 → 行內影像歸檔庫',
                outputSystem: '信託核心系統',
                isOcr: '是',
                volume: '500',
                printed: '是',
                clear: '是',
                complexity: '低',
                avgPages: '4',
                unitCostPerPage: '1',
                targetFields: [
                  { name: '地段地號', hasPii: '無', maskedContent: '', exampleAnswer: '大安段二小段 0123-0000', notes: '' },
                  { name: '所有權人姓名', hasPii: '有', maskedContent: '王○明', exampleAnswer: '王小明', notes: '' },
                  { name: '統一編號', hasPii: '有_不需遮蔽', maskedContent: '', exampleAnswer: '12345678', notes: '內部核對不遮蔽' }
                ],
                layoutImages: []
              },
              {
                name: '建物登記謄本',
                sourceA: '臨櫃收件掃描',
                noBranchB1: true,
                transferAB1: '無',
                storageB1: '無',
                transferAB2: '系統自動拋轉',
                storageB2: '行內影像歸檔庫',
                entrySystem: '信託核心系統',
                hasTempStorage: false,
                tempStorage: '',
                transferB2C: 'API 即時串接',
                transferCD: 'API 即時串接',
                storageD: '信託核心系統',
                inputSystem: '臨櫃收件掃描 → 行內影像歸檔庫',
                outputSystem: '信託核心系統',
                isOcr: '是',
                volume: '400',
                printed: '少量手寫',
                clear: '是',
                complexity: '中',
                avgPages: '6',
                unitCostPerPage: '3',
                targetFields: [
                  { name: '建號', hasPii: '無', maskedContent: '', exampleAnswer: '00456-000', notes: '' },
                  { name: '總面積', hasPii: '無', maskedContent: '', exampleAnswer: '128.50 平方公尺', notes: '' }
                ],
                layoutImages: []
              }
            ]
          }
        };
      }
    },
    ocr_exp: {
      label: 'OCR 既有案件擴充',
      editNode: 'ocr',
      resultNode: 'out_ocr_fast',
      build() {
        const fm = makeBaseForm('信託謄本辨識新增欄位擴充', 'yes');
        fm.route = '文件辨識 (快速驗測申請)';
        fm.ocrProposalType = '快速驗測';
        return {
          history: ['triage', 'scenario', 'ocr', 'start'],
          _pendingOutcome: 'out_ocr_fast',
          _activeScenarioKey: 'ocr',
          choices: { triage: 'ai', scenario: ['ocr'] },
          form: fm,
          users: [{ unit: '信託業務處', role: '信託作業經辦', count: '12', task: '補登信託他項權利欄位', freq: '每日', minutes: '', times: '' }],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'overall', overallPeriod: 'month', task: '他項權利部人工補登作業', currentHours: '60', futureHours: '15' })
          ],
          ocr: {
            isExpansion: '是',
            expansionMode: 'cross_unit',
            sourceOwnerUnit: '消金審查處 徵審科',
            previousCaseNo: 'OCR-2025-018',
            previousFte: '1.2',
            hasNewFte: '是',
            apiCostStatus: 'pending',
            apiCostAmount: '',
            ocrAnnualFteCost: '1000000',
            sampleAck: true,
            previousDocuments: [
              {
                name: '土地登記謄本',
                fields: '他項權利人、設定金額',
                fieldItems: [
                  { name: '地段地號', change: '保留', newName: '' },
                  { name: '他項權利設定金額', change: '新增', newName: '' }
                ],
                targetFields: [
                  { name: '他項權利設定金額', hasPii: '無', maskedContent: '', exampleAnswer: '新台幣 12,000,000 元', notes: '（跨單位共用新增）' }
                ],
                layoutImages: []
              }
            ],
            newDocuments: [],
            docs: [blankDoc()]
          }
        };
      }
    },
    km_general: {
      label: 'KM2.0 通用型提案',
      showcase: { order: 3, icon: '🔎', title: '分行人員內部規章檢索', tag: '知識檢索（KM2.0）', desc: '提案重點：檢索文件範圍與權限規劃、查詢入口設定，及效益估算。' },
      editNode: 'km_benefit',
      resultNode: 'out_km2g',
      build() {
        const fm = makeBaseForm('分行人員內部規章檢索', 'all');
        fm.fastTrack = 'km2';
        fm.kmSourcePrivate = '否';
        fm.kmInterface = 'KM 知識檢索平台';
        fm.route = '下載 KM2.0 通用型需求評估表並向智金處提案';
        return {
          history: ['triage', 'scenario', 'km1', 'km_benefit', 'start'],
          _pendingOutcome: 'out_km2g',
          _activeScenarioKey: 'km',
          choices: { triage: 'ai', scenario: ['km'], kmUserScope: 'all', kmDocType: 'docs_multi', kmPlatform: 'km_platform', km_sources: ['bank_docs'] },
          form: fm,
          users: [{ unit: '全行分行', role: '臨櫃行員', count: '120', task: '查詢內規、作業手冊與產品規範', freq: '每日', minutes: '', times: '' }],
          kmDocuments: [
            { name: '存匯作業手冊與內規', source: 'bank_docs', location: '銀行文件庫／存匯專區', count: '85', owner: '', audience: '', frequency: '' },
            { name: '理財商品規範說明書', source: 'bank_docs', location: '銀行文件庫／財管專區', count: '140', owner: '', audience: '', frequency: '' }
          ],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'per_person', task: '臨櫃查詢規章與作業手冊', peopleCount: '120', frequencyCount: '2', frequencyUnit: 'day', currentMinutes: '8', futureMinutes: '2' })
          ]
        };
      }
    },
    km_private: {
      label: 'KM2.0 專用型提案',
      editNode: 'km_benefit',
      resultNode: 'out_km_interview',
      build() {
        const fm = makeBaseForm('法遵人員專案規範檢索', 'yes');
        fm.fastTrack = 'km2';
        fm.kmSourcePrivate = '是';
        fm.kmInterface = '處部專屬 TEAMS';
        fm.kmDrawioNotice = '另需另外申請權限設計／系統串接';
        fm.route = '下載 KM2.0 專用型需求評估表並向智金處提案';
        return {
          history: ['triage', 'scenario', 'km1', 'km_benefit', 'start'],
          _pendingOutcome: 'out_km_interview',
          _activeScenarioKey: 'km',
          choices: { triage: 'ai', scenario: ['km'], kmUserScope: 'dept', kmDocType: 'docs_multi', kmPlatform: 'dept_teams', km_sources: ['dept_private'] },
          form: fm,
          users: [{ unit: '法令遵循處', role: '法遵經辦', count: '25', task: '查閱內部函釋、裁罰案例與審查紀錄', freq: '每日', minutes: '', times: '' }],
          kmDocuments: [
            { name: '處部內部函釋與案例彙編', source: 'dept_private', location: '法遵處 SharePoint 專區', count: '60', owner: '林科長（#23456）', audience: '法遵處全體同仁', frequency: '每月更新' }
          ],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'overall', overallPeriod: 'month', task: '查詢歷史函釋與內部法遵案例', currentHours: '150', futureHours: '45' })
          ]
        };
      }
    }
  };
};
