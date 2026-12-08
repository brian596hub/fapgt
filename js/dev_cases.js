/*
 * 開發者測試模式 — 20 個真實底稿評估案例庫（依類別分類）
 * ------------------------------------------------------------
 * - 來源：《評估案討論_底稿(流程圖設計).pptx》全 20 頁案例。
 * - 僅供 Ctrl+Shift+D 開發者測試模式載入與一鍵下載範例 PPTX，不影響首頁「經典案例一鍵體驗」。
 * - 分類代碼（category）：
 *     km  ：知識檢索 KM 2.0（6 案）
 *     ocr ：OCR 文件辨識（3 案）
 *     gen ：一般案：生成／翻譯／摘要（6 案）
 *     chk ：一般案：檢核／比對／自動化（5 案）
 */
window.FAPGT_DEV_CASES_FACTORY = function (h) {
  const blankBenefit = h.blankBenefit;
  const blankUseUnit = h.blankUseUnit;

  function makeForm(opts) {
    const useSameUnit = opts.useSameUnit || 'yes';
    return {
      projectName: opts.projectName,
      projectGoal: opts.projectGoal || '',
      division: opts.division || '總行單位',
      dept: opts.dept || '',
      section: opts.section || '',
      name: opts.name || '測試窗口',
      ext: opts.ext || '#1000',
      email: '',
      useSameUnit,
      useUnits: useSameUnit === 'no'
        ? (opts.useUnits || [{ division: opts.division || '使用單位', dept: opts.dept || '', testerName: '測試窗口' }])
        : [blankUseUnit()],
      benefitFocus: 'both',
      benefit: opts.benefit || '',
      hasSys: opts.hasSys || '架設或串接現有系統',
      hasPII: opts.hasPII || '無個資',
      hasBudget: opts.hasBudget || '無預算',
      budgetInfo: opts.budgetInfo || '',
      annualFteCost: opts.annualFteCost || '1000000',
      outsourceLabel: opts.outsourceLabel || '',
      outsourceUnitCost: opts.outsourceUnitCost || '',
      outsourceMonthlyCases: opts.outsourceMonthlyCases || '',
      channel: opts.channel || '於行內 Web 平台或既有作業系統中使用',
      output: opts.output || '依業務情境自動產出摘要、檢核結果或結構化清單',
      kmCurrentPain: opts.kmCurrentPain || ''
    };
  }

  function makeOcrDoc(d) {
    return Object.assign({
      name: '辨識文件',
      sourceA: '臨櫃／線上進件影像',
      noBranchB1: true,
      transferAB1: '無',
      storageB1: '無',
      transferAB2: '系統自動拋轉',
      storageB2: '個金文件影像管理系統',
      transferB2C: 'API 即時串接',
      transferCD: 'API 即時串接',
      storageD: '核心徵審／作業系統',
      inputSystem: '影像管理系統',
      outputSystem: '核心作業系統',
      isOcr: '是',
      volume: '300',
      printed: '是',
      clear: '是',
      complexity: '中',
      avgPages: '2',
      unitCostPerPage: '1',
      targetFields: [
        { name: '姓名', exampleAnswer: '王小明', hasPii: '有', maskedContent: '姓名遮蔽中間字', notes: '' },
        { name: '身分證字號', exampleAnswer: 'A123456789', hasPii: '有', maskedContent: '後四碼遮蔽', notes: '' }
      ]
    }, d);
  }

  function makeKmCase(cfg) {
    const isPrivate = Boolean(cfg.isPrivate);
    const fm = makeForm({
      projectName: cfg.projectName,
      projectGoal: cfg.projectGoal,
      division: cfg.division,
      dept: cfg.dept,
      section: cfg.section,
      useSameUnit: cfg.useSameUnit || 'no',
      useUnits: cfg.useUnits,
      benefit: cfg.benefit,
      hasSys: cfg.hasSys || '無',
      hasPII: '無個資',
      hasBudget: '無預算',
      kmCurrentPain: cfg.kmCurrentPain
    });
    fm.fastTrack = 'km2';
    fm.kmSourcePrivate = isPrivate ? '是' : '否';
    fm.kmInterface = isPrivate ? '處部專屬 TEAMS' : 'KM 知識檢索平台';
    fm.route = isPrivate ? '下載 KM2.0 專用型需求評估表並向智金處提案' : '下載 KM2.0 通用型需求評估表並向智金處提案';
    if (isPrivate) fm.kmDrawioNotice = '另需申請權限設計／系統串接';
    const resultNode = isPrivate ? 'out_km_interview' : 'out_km2g';
    return {
      category: 'km',
      label: cfg.label,
      editNode: 'km_benefit',
      resultNode,
      build() {
        return {
          history: ['triage', 'scenario', 'km1', 'km_benefit', 'start'],
          _pendingOutcome: resultNode,
          _activeScenarioKey: 'km',
          choices: {
            triage: 'ai',
            scenario: ['km'],
            kmUserScope: isPrivate ? 'dept' : 'all',
            kmDocType: 'docs_multi',
            kmPlatform: isPrivate ? 'dept_teams' : 'km_platform',
            km_sources: [isPrivate ? 'dept_private' : 'bank_docs']
          },
          form: fm,
          users: cfg.users,
          kmDocuments: cfg.kmDocuments,
          benefits: cfg.benefits
        };
      }
    };
  }

  return {
    /* ================= 1. 知識檢索 KM 2.0（6 案） ================= */
    case_04_km_trust: makeKmCase({
      label: '#04 理專信託知識查找',
      projectName: '理專信託知識查找',
      projectGoal: '建立個人信託統一知識入口，降低前線查找時間並減輕信託專家重複諮詢負擔',
      division: '信託業務處', dept: '財管信託商品科', section: '',
      useSameUnit: 'no',
      useUnits: [{ division: '財富管理總處', dept: '全行分行理專與OP', testerName: '信託商品科窗口' }],
      kmCurrentPain: '個人信託契約、規章與作業資訊分散於 EIP、M+ 與 Email；專家常外出陪訪難即時回覆',
      benefit: '縮短前線理專與分行 OP 查找個人信託規章時間，並減輕信託專家重複電話與郵件諮詢負擔。',
      users: [
        { unit: '全行分行', role: '前線理專與分行OP', count: '1000', task: '處理客戶個人信託需求並查詢規章辦法與作業流程', freq: '每日', minutes: '', times: '' },
        { unit: '信託業務處', role: '信託專家(PM)', count: '16', task: '彙整個人信託行政資訊並回覆前線諮詢', freq: '每日', minutes: '', times: '' }
      ],
      kmDocuments: [
        { name: '個人信託契約與規章辦法', source: 'bank_docs', location: 'EIP 文件庫', count: '65', owner: '財管信託商品科', audience: '全行理專及分行OP', frequency: '不定期更新' },
        { name: '信託作業流程與常見問答', source: 'bank_docs', location: 'EIP／M+／Email公告', count: '45', owner: '財管信託商品科', audience: '全行理專及分行OP', frequency: '每月更新' }
      ],
      benefits: [
        Object.assign(blankBenefit(), { calcMode: 'per_person', task: '前線查找個人信託規章與等待專家回覆', peopleCount: '1000', frequencyCount: '8', frequencyUnit: 'month', currentMinutes: '15', futureMinutes: '3' })
      ]
    }),

    case_05_km_fin_asset: makeKmCase({
      label: '#05 金融資產融資知識查找',
      projectName: '金融資產融資知識查找',
      projectGoal: '統一金融資產融資商品規範與表單檢索，避免誤用並減少 RM 頻繁致電 PM',
      division: '財管存授業務處', dept: '金融資產融資科', section: '財管自助金融科',
      useSameUnit: 'no',
      useUnits: [{ division: '財富管理總處', dept: 'RM／PS／授信輔銷', testerName: '金融資產融資科窗口' }],
      kmCurrentPain: '商品文件多元（規範、作業規定、表單、教案共190份），前線擔心誤用故頻繁致電 PM 詢問',
      benefit: '全行 1,202 名使用者即時精準檢索 190 份商品文件與指定表單，預估合計節省約 13.75 FTE。',
      users: [
        { unit: '財管存授業務處', role: '金融資產PM', count: '8', task: '規劃金融資產融資商品並回覆前線諮詢', freq: '每日', minutes: '', times: '' },
        { unit: '財富管理總處', role: '授信輔銷', count: '16', task: '協助前線承作融資案件與規章確認', freq: '每日', minutes: '', times: '' },
        { unit: '財富管理總處', role: 'PS(含專區)', count: '213', task: '協助商品說明與案件進件作業', freq: '每日', minutes: '', times: '' },
        { unit: '全行分行', role: 'RM 理專', count: '965', task: '第一線承作金融資產融資並查詢適用表單規範', freq: '每日', minutes: '', times: '' }
      ],
      kmDocuments: [
        { name: '金融資產融資商品規範與作業規定', source: 'bank_docs', location: 'EIP 文件庫', count: '110', owner: '金融資產融資科', audience: 'RM／PS／授信輔銷', frequency: '每月更新' },
        { name: '融資申請表單與教育訓練教材', source: 'bank_docs', location: 'EIP 文件庫', count: '80', owner: '金融資產融資科', audience: 'RM／PS／授信輔銷', frequency: '每季更新' }
      ],
      benefits: [
        Object.assign(blankBenefit(), { calcMode: 'overall', overallPeriod: 'month', task: '全行 1,202 人查詢金融資產融資文件與諮詢回覆', currentHours: '2450', futureHours: '602' })
      ]
    }),

    case_06_km_invest: makeKmCase({
      label: '#06 理專投資知識查找',
      projectName: '理專投資知識查找',
      projectGoal: '解決海外債、基金、股票商品資料夾層級深與閱讀耗時問題，提升前線即時回覆效率',
      division: '投資商品處', dept: '投資商品科', section: '',
      useSameUnit: 'no',
      useUnits: [{ division: '財富管理總處', dept: '前線理專／FA／分行作業', testerName: '投資商品處窗口' }],
      kmCurrentPain: 'EIP 各商品資料夾層級繁多、文件量大且重點閱讀不易，前線高頻致電詢問 FA 與商品 PM',
      benefit: '加速理專查詢海外債、基金、股票等商品銷售分析與系統操作，顯著降低 FA 與 PM 重複答詢負擔。',
      users: [
        { unit: '全行分行', role: '前線理專與分行作業', count: '900', task: '查詢海外債、基金、股票商品資訊與系統操作', freq: '每日', minutes: '', times: '' },
        { unit: '投資商品處', role: '商品PM與FA', count: '35', task: '維護投資商品資訊並回覆前線諮詢', freq: '每日', minutes: '', times: '' }
      ],
      kmDocuments: [
        { name: '海外債／基金／股票商品銷售分析與規範', source: 'bank_docs', location: 'EIP 商品資料夾／銀行文件庫', count: '220', owner: '投資商品處', audience: '全行理專及分行作業', frequency: '每週更新' }
      ],
      benefits: [
        Object.assign(blankBenefit(), { calcMode: 'per_person', task: '查找投資商品文件與重點摘要確認', peopleCount: '900', frequencyCount: '12', frequencyUnit: 'month', currentMinutes: '12', futureMinutes: '3' })
      ]
    }),

    case_18_km_ins: makeKmCase({
      label: '#18 理專保險知識查找',
      projectName: '理專保險知識查找',
      projectGoal: '整合產壽險行政規章、證照登錄與教育訓練規範至單一入口，降低新人與前線重複詢問',
      division: '保險商品處', dept: '保險行政科', section: '',
      useSameUnit: 'no',
      useUnits: [{ division: '財富管理總處', dept: '產壽險銷售人員／IA／分行OP', testerName: '保險行政科窗口' }],
      kmCurrentPain: '產壽險規章辦法散布於 EIP 保險專區、M+、Mail 與公佈欄，前線（尤以新人）不易查找而頻繁致電行政科',
      benefit: '讓銷售人員、IA 與分行作業人員一站查詢保險行政規範、證照換證與教案，大幅減輕行政科諮詢負荷。',
      users: [
        { unit: '全行分行', role: '產壽險銷售／IA／分行OP', count: '1100', task: '查詢保險銷售行政規範、證照登錄換證與法定訓練', freq: '每週', minutes: '', times: '' },
        { unit: '保險商品處', role: '保險行政科同仁', count: '12', task: '彙整公告保險行政資訊並回覆前線疑問', freq: '每日', minutes: '', times: '' }
      ],
      kmDocuments: [
        { name: '產壽險行政規章、作業流程與操作手冊', source: 'bank_docs', location: 'EIP 保險專區／公佈欄', count: '150', owner: '保險行政科', audience: '前線銷售／IA／分行OP', frequency: '每月更新' },
        { name: '簡易教案與壽險行政小幫手彙編', source: 'bank_docs', location: 'EIP／M+／Mail', count: '60', owner: '保險行政科', audience: '前線銷售／IA／分行OP', frequency: '不定期更新' }
      ],
      benefits: [
        Object.assign(blankBenefit(), { calcMode: 'per_person', task: '前線查找產壽險行政規範與證照作業', peopleCount: '1100', frequencyCount: '8', frequencyUnit: 'month', currentMinutes: '10', futureMinutes: '2' })
      ]
    }),

    case_19_km_fm_ops: makeKmCase({
      label: '#19 金市作服內部知識查找',
      projectName: '金市作服內部知識查找',
      projectGoal: '集中管理颱風天、幣別交割 Cut Off Time、遠期外匯檢核等例外處理手稿，縮短查找至 5 分鐘內',
      division: '金市作業服務部', dept: '外匯及衍商／有價證券／交割結算／擔保品科', section: '',
      isPrivate: true,
      useSameUnit: 'yes',
      kmCurrentPain: '特殊情境手稿、截圖與歷史郵件散落各經辦個人電腦且命名不一，每次查找或詢問資深同仁耗時 30–60 分鐘',
      benefit: '例外情境檢索時間由 30–60 分鐘縮短至 5 分鐘內，每次節省 25–55 分鐘並建立部門標準知識庫。',
      users: [
        { unit: '金市作業服務部', role: '轄下 4 科作業經辦', count: '47', task: '處理外匯、衍商、有價證券及擔保品之日常交割與例外情境作業', freq: '每週', minutes: '', times: '' }
      ],
      kmDocuments: [
        { name: '颱風天作業流程／交割 Cut Off Time／遠匯文件檢核手稿', source: 'dept_private', location: '部門共用槽與個人經驗手稿', count: '85', owner: '金市作業服務部各科主管', audience: '金市作業服務部 47 人', frequency: '每季更新' }
      ],
      benefits: [
        Object.assign(blankBenefit(), { calcMode: 'per_person', task: '例外情境查找檔案與詢問資深同仁', peopleCount: '47', frequencyCount: '8', frequencyUnit: 'month', currentMinutes: '45', futureMinutes: '5' })
      ]
    }),

    case_20_km_risk: makeKmCase({
      label: '#20 風險管理內部知識查找',
      projectName: '風險管理內部知識查找',
      projectGoal: '提升法金信評 QA 與 RAROC 貸前試算文件語意檢索率，減少 ARM 來電與模型／信用科重複答詢',
      division: '風險管理部', dept: '信用風險管理科／信用模型開發科', section: '',
      isPrivate: true,
      useSameUnit: 'no',
      useUnits: [{ division: '法國金總處', dept: '全體 ARM（約 424 名）', testerName: '風管部窗口' }],
      kmCurrentPain: '現行數位幫手僅支援關鍵字查詢效率低，ARM 查不到即反覆致電與發信詢問風管部兩科同仁',
      benefit: '法金信評 QA 預估 50% 自助解決（約 0.12 FTE）；法金 RAROC 諮詢預估 70% 自助解決（約 0.26 FTE），合計約 0.38 FTE。',
      users: [
        { unit: '法國金總處', role: '法金 ARM', count: '424', task: '操作徵審系統查詢 RAROC 指標、貸前試算與信評規範', freq: '每週', minutes: '', times: '' },
        { unit: '風險管理部', role: '信用科與模型科同仁', count: '12', task: '維護制度文件並回覆 ARM 電話與郵件諮詢', freq: '每日', minutes: '', times: '' }
      ],
      kmDocuments: [
        { name: '法金 RAROC 年度指標與貸前試算操作手冊（中英文）', source: 'dept_private', location: '風管部文件庫／數位幫手', count: '45', owner: '信用風險管理科', audience: '法國金總處 ARM', frequency: '每年更新' },
        { name: '法金信用評等表、EL 表與評等辦法', source: 'dept_private', location: '風管部文件庫／數位幫手', count: '35', owner: '信用模型開發科', audience: '法國金總處 ARM', frequency: '每年更新' }
      ],
      benefits: [
        Object.assign(blankBenefit(), { calcMode: 'overall', overallPeriod: 'year', task: '法金信評 QA（0.12 FTE）與 RAROC 諮詢（0.26 FTE）', currentHours: '1020', futureHours: '407' })
      ]
    }),

    /* ================= 2. OCR 文件辨識（3 案） ================= */
    case_07_ocr_cc: {
      category: 'ocr',
      label: '#07 信用卡申請資料 OCR',
      editNode: 'ocr',
      resultNode: 'out_ocr_fast',
      build() {
        const fm = makeForm({
          projectName: '信用卡申請資料OCR',
          projectGoal: '導入 AI OCR 自動擷取信用卡申請書、身分證及財力證明欄位，大幅降低委外與約聘登打費用',
          division: '作業服務總部', dept: '信用卡作業科', section: '',
          useSameUnit: 'yes', hasPII: '有個資',
          benefit: '預估節省委外費用約 154 萬元／年及約聘人力費用約 10 萬元／年，並加速核卡時效。'
        });
        fm.route = '文件辨識 (快速驗測申請)';
        fm.ocrProposalType = '快速驗測';
        return {
          history: ['triage', 'scenario', 'ocr', 'start'],
          _pendingOutcome: 'out_ocr_fast',
          _activeScenarioKey: 'ocr',
          choices: { triage: 'ai', scenario: ['ocr'] },
          form: fm,
          users: [{ unit: '作業服務總部', role: '信用卡登打與覆核人員', count: '18', task: '登打與核對信用卡進件申請書、身分證與財力證明', freq: '每日', minutes: '', times: '' }],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'total', totalPeriod: 'month', task: '信用卡申請資料登打與欄位檢核', totalVolume: '6000', currentMinutes: '6', futureMinutes: '1.5' })
          ],
          ocr: {
            isExpansion: '否', expansionMode: 'self', sourceOwnerUnit: '',
            apiCostStatus: 'pending', apiCostAmount: '', ocrAnnualFteCost: '1000000', sampleAck: true,
            docs: [
              makeOcrDoc({ name: '信用卡紙本申請書', volume: '2500', avgPages: '2', complexity: '中', storageD: '信用卡徵審系統' }),
              makeOcrDoc({ name: '身分證正反面影像', volume: '6000', avgPages: '1', complexity: '低', storageD: '信用卡徵審系統' }),
              makeOcrDoc({ name: '薪資轉帳／扣繳憑單', volume: '3500', avgPages: '2', complexity: '中', storageD: '信用卡徵審系統' }),
              makeOcrDoc({ name: '存摺封面與明細財力證明', volume: '2000', avgPages: '3', complexity: '高', unitCostPerPage: '3', storageD: '信用卡徵審系統' })
            ]
          }
        };
      }
    },

    case_08_ocr_mortgage: {
      category: 'ocr',
      label: '#08 房貸申請資料 OCR',
      editNode: 'ocr',
      resultNode: 'out_ocr_fast',
      build() {
        const fm = makeForm({
          projectName: '房貸申請資料OCR',
          projectGoal: '以 AI OCR 取代委外一登與二登重複登打，僅由人工校正差異，節省委外費用約 30 萬元／年',
          division: '作業服務總部', dept: '消金作業服務部', section: '',
          useSameUnit: 'yes', hasPII: '有個資',
          benefit: '節省委外費用約 30 萬元／年（線上申請身分證 3,600 件/年、5.03 分/件；紙本申請文件 4,800 件/年、13.66 分/件）。'
        });
        fm.route = '文件辨識 (快速驗測申請)';
        fm.ocrProposalType = '快速驗測';
        return {
          history: ['triage', 'scenario', 'ocr', 'start'],
          _pendingOutcome: 'out_ocr_fast',
          _activeScenarioKey: 'ocr',
          choices: { triage: 'ai', scenario: ['ocr'] },
          form: fm,
          users: [{ unit: '作業服務總部', role: '委外登打與覆核人力', count: '10', task: '線上身分證與紙本房貸申請文件對位登打（一、二、三登）', freq: '每日', minutes: '', times: '' }],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'total', totalPeriod: 'month', task: '線上房貸身分證登打（3,600件/年）', totalVolume: '300', currentMinutes: '5.03', futureMinutes: '1.2' }),
            Object.assign(blankBenefit(), { calcMode: 'total', totalPeriod: 'month', task: '紙本房貸申請文件登打（4,800件/年）', totalVolume: '400', currentMinutes: '13.66', futureMinutes: '3.5' })
          ],
          ocr: {
            isExpansion: '否', expansionMode: 'self', sourceOwnerUnit: '',
            apiCostStatus: 'pending', apiCostAmount: '', ocrAnnualFteCost: '1000000', sampleAck: true,
            docs: [
              makeOcrDoc({ name: '線上房貸申請身分證', sourceA: '線上房貸申請平台', volume: '300', avgPages: '1', complexity: '低', storageB2: '個金文件影像管理系統', storageD: '個金文件影像管理系統' }),
              makeOcrDoc({ name: '紙本房貸申請書（含身分證／居留證）', sourceA: '分行紙本掃描', volume: '400', avgPages: '4', complexity: '中', storageB2: '個金文件影像管理系統', storageD: '個金文件影像管理系統' }),
              makeOcrDoc({ name: '同一關係人資料表', sourceA: '分行紙本掃描', volume: '400', avgPages: '2', complexity: '中', storageB2: '個金文件影像管理系統', storageD: '個金文件影像管理系統' })
            ]
          }
        };
      }
    },

    case_16_ocr_trust_deed: {
      category: 'ocr',
      label: '#16 信託作業人員謄本辨識',
      editNode: 'ocr',
      resultNode: 'out_ocr_fast',
      build() {
        const fm = makeForm({
          projectName: '信託作業人員謄本辨識',
          projectGoal: '自動辨識不動產信託土地與建物權狀謄本（35／40 欄）匯入 AS400，大幅降低登打與覆核時間及錯誤率',
          division: '信託業務處', dept: '信託作業科', section: '',
          useSameUnit: 'yes', hasPII: '有個資',
          benefit: '大幅減少預售屋大量權狀謄本人工登打（12分/份）與覆核（3分/份）工時，降低中英數字交雜輸入錯誤率。'
        });
        fm.route = '文件辨識 (快速驗測申請)';
        fm.ocrProposalType = '快速驗測';
        return {
          history: ['triage', 'scenario', 'ocr', 'start'],
          _pendingOutcome: 'out_ocr_fast',
          _activeScenarioKey: 'ocr',
          choices: { triage: 'ai', scenario: ['ocr'] },
          form: fm,
          users: [
            { unit: '信託業務處', role: '登打人員', count: '6', task: '判讀紙本權狀謄本逐筆登打入 Excel（約 12 分/份）', freq: '每日', minutes: '', times: '' },
            { unit: '信託業務處', role: '覆核人員', count: '6', task: '比對紙本與 Excel 正確性並上傳 AS400（約 3 分/份）', freq: '每日', minutes: '', times: '' }
          ],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'total', totalPeriod: 'month', task: '土地與建物權狀謄本登打與覆核', totalVolume: '800', currentMinutes: '15', futureMinutes: '3' })
          ],
          ocr: {
            isExpansion: '否', expansionMode: 'self', sourceOwnerUnit: '',
            apiCostStatus: 'pending', apiCostAmount: '', ocrAnnualFteCost: '1000000', sampleAck: true,
            docs: [
              makeOcrDoc({ name: '土地權狀與登記謄本（35欄）', sourceA: '紙本掃描', volume: '400', avgPages: '3', complexity: '中', storageD: 'AS400 系統' }),
              makeOcrDoc({ name: '建物權狀與登記謄本（40欄）', sourceA: '紙本掃描', volume: '400', avgPages: '4', complexity: '中', storageD: 'AS400 系統' })
            ]
          }
        };
      }
    },

    /* ================= 3. 一般案：內容生成／翻譯／摘要（6 案） ================= */
    case_01_gen_overseas_tr: {
      category: 'gen',
      label: '#01 海外教育訓練文件翻譯',
      editNode: 'wwwww',
      resultNode: 'out_propose',
      build() {
        const fm = makeForm({
          projectName: '海外教育訓練文件翻譯',
          projectGoal: '整合多語 AI 翻譯與外語字幕合成，降低委外翻譯費並提升海內外同仁規章訓練覆蓋率',
          division: '法金業管部', dept: '海外業務科', section: '',
          useSameUnit: 'no',
          useUnits: [{ division: '法國金總處', dept: '海內外 ARM（391 人）', testerName: '法金業管部窗口' }],
          hasSys: '無', hasPII: '無個資',
          outsourceLabel: '翻譯社外語翻譯費節省', outsourceUnitCost: '6667', outsourceMonthlyCases: '10',
          benefit: 'AI 互動課程預估每年節省講師授課 888 小時（0.55 FTE）；整合多語翻譯工具年度可節省委外費用約新台幣 80 萬元。',
          channel: '行內多語翻譯與線上訓練平台',
          output: '外語版規章辦法、教育訓練簡報與合成外語字幕教學影片'
        });
        return {
          history: ['triage', 'scenario', 'wwwww', 'start'],
          _pendingOutcome: 'out_propose', _activeScenarioKey: 'gen',
          choices: { triage: 'ai', scenario: ['gen'] },
          form: fm,
          users: [
            { unit: '法金總處', role: '法金國內ARM', count: '311', task: '研讀本行規章辦法與參與海外相關教育訓練', freq: '每月', minutes: '', times: '' },
            { unit: '法金總處', role: '法金海外ARM', count: '41', task: '研讀外語版規章辦法與線上課程學習', freq: '每月', minutes: '', times: '' },
            { unit: '國金總處', role: '國金國內ARM', count: '24', task: '準備中文教材並協助跨國業務訓練', freq: '每月', minutes: '', times: '' },
            { unit: '國金總處', role: '國金海外ARM', count: '15', task: '研讀外語版規章教材與參與線上訓練', freq: '每月', minutes: '', times: '' }
          ],
          workflowSteps: [
            { id: 's1', name: '準備中文規章與教材', roles: ['國金國內ARM'], roleCustom: '', action: '業務單位整理中文版規章辦法、簡報與教學教材', pain: '', frequency: '每月', system: '行內文件庫', isAiAssisted: false, aiHelp: '', manualWork: '維持由業務單位準備中文版來源教材' },
            { id: 's2', name: '委外翻譯社翻譯成外語', roles: ['國金國內ARM'], roleCustom: '', action: '將中文規章與教材委外翻譯社翻譯並自行製作外語簡報', pain: '教材更新需人工委外翻譯，成本高且時效不足、語意可能不一致', frequency: '每月', system: 'Email', isAiAssisted: true, aiHelp: 'AI 自動翻譯外語規章辦法、簡報與教材內容', manualWork: '業務人員檢視專有名詞與語意正確性' },
            { id: 's3', name: '真人線上外語教學', roles: ['國金國內ARM'], roleCustom: '', action: '安排講師進行真人線上外語講解', pain: '人工授課無法彈性安排時段，訓練覆蓋率有限且缺乏互動', frequency: '每月', system: '線上會議', stage: 'asis_only', isAiAssisted: false, aiHelp: '', manualWork: '' },
            { id: 's4', name: '程式合成外語字幕並線上播放', roles: ['法金海外ARM'], roleCustom: '', action: '', pain: '', frequency: '每月', system: '學習平台', stage: 'tobe_only', isAiAssisted: true, aiHelp: '程式自動合成外語字幕並上架供重複學習', manualWork: '人員確認字幕無誤後公告' }
          ],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'overall', overallPeriod: 'year', task: '講師外語授課與教材翻譯作業', currentHours: '1088', futureHours: '200' })
          ],
          systems: [], piiItems: []
        };
      }
    },

    case_03_gen_mkt_asset: {
      category: 'gen',
      label: '#03 行銷廣宣素材生成',
      editNode: 'wwwww',
      resultNode: 'out_propose',
      build() {
        const fm = makeForm({
          projectName: '行銷廣宣素材生成',
          projectGoal: 'AI 依分眾客群生成差異化廣宣素材並結合推送成效追蹤，縮短 PM 與設計反覆溝通時間',
          division: '財管績效暨客群處', dept: '穩智客群科', section: '',
          useSameUnit: 'no',
          useUnits: [{ division: '財富管理總處', dept: '商品PM／廣宣設計科／SRM與RM', testerName: '穩智客群科窗口' }],
          benefit: '減少商品 PM 與廣宣設計科反覆溝通（原約 2 小時/次、約 400 件/年），並實現分眾廣宣與客戶點擊追蹤。',
          channel: '財管數位行銷助理平台',
          output: '分眾 LINE 廣宣素材草稿與發送點擊追蹤報表'
        });
        return {
          history: ['triage', 'scenario', 'wwwww', 'start'],
          _pendingOutcome: 'out_propose', _activeScenarioKey: 'gen',
          choices: { triage: 'ai', scenario: ['gen'] },
          form: fm,
          users: [
            { unit: '財富管理總處', role: '商品PM', count: '30', task: '提出廣宣需求申請單、確認素材並送廣宣裁決與上架', freq: '每週', minutes: '', times: '' },
            { unit: '品牌永續部', role: '廣宣設計同仁', count: '6', task: '依商品 PM 需求設計廣宣素材', freq: '每日', minutes: '', times: '' },
            { unit: '全行分行', role: 'SRM／RM', count: '900', task: '透過數位行銷助理推送廣宣予轄下客戶', freq: '每週', minutes: '', times: '' }
          ],
          workflowSteps: [
            { id: 's1', name: '提出廣宣需求與素材設計', roles: ['商品PM', '廣宣設計同仁'], roleCustom: '', action: '商品 PM 提出廣宣需求單，由廣宣設計科製作廣宣物並反覆確認', pain: 'PM 與設計科反覆來回修改溝通耗時，且未依客群分眾製作素材', frequency: '每週', system: '財管數位行銷助理', isAiAssisted: true, aiHelp: 'AI 依產品亮點與分眾客群自動生成多版廣宣素材初稿', manualWork: '商品 PM 確認並微調文案',
              branch: {
                kind: 'condition', condition: '素材是否符合需求與規範',
                paths: [
                  { label: '符合送廣宣裁決', endsFlow: false, steps: [{ id: 's1_a1', name: '提出廣宣裁決表審核', action: '送單位主管、法遵與設計科審核', pain: '人工檢視合規條文耗時', frequency: '每週', system: '簽核系統', isAiAssisted: true, aiHelp: 'AI 預先檢核廣宣禁語與法遵要點', manualWork: '主管與法遵覆核決行' }] },
                  { label: '不符合退回修正', endsFlow: true, steps: [{ id: 's1_b1', name: '退回設計調整重作', action: '依意見重新調整版面與文案', pain: '反覆修改拉長上架時程', frequency: '每週', system: '設計工具', isAiAssisted: true, aiHelp: '依修正意見一鍵重新生成調整版本', manualWork: 'PM 複查確認' }] }
                ]
              }
            },
            { id: 's2', name: '上架推送與客戶成效追蹤', roles: ['SRM／RM'], roleCustom: '', action: '上架定稿 LINE 廣宣物供 SRM/RM 發送予客戶', pain: '發送後無法追蹤客戶點擊與開啟行為，難以進一步經營', frequency: '每週', system: '財管數位行銷助理', isAiAssisted: true, aiHelp: '自動記錄客戶點擊行為並推薦後續經營切入點', manualWork: 'RM 依成效清單跟進高意向客戶' }
          ],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'total', totalPeriod: 'year', task: '廣宣素材製作與反覆溝通修正（約400件/年）', totalVolume: '400', currentMinutes: '120', futureMinutes: '40' })
          ],
          systems: [{ name: '財管數位行銷助理', status: '既有', devType: '行內自建', vendor: '數位金融處', devCost: '' }],
          piiItems: []
        };
      }
    },

    case_09_gen_debt_voice: {
      category: 'gen',
      label: '#09 債協語音面談紀錄生成',
      editNode: 'wwwww',
      resultNode: 'out_propose',
      build() {
        const fm = makeForm({
          projectName: '債協語音面談紀錄生成',
          projectGoal: '運用 ASR＋去敏＋LLM 自動產出消債協商訪談摘要（7 大項）與面談紀錄表，因應案件量年增 50%',
          division: '債權管理部', dept: '消債協商中心', section: '',
          useSameUnit: 'yes', hasPII: '有個資',
          benefit: '因應主辦案件量自 600 件成長至 1,400 件/年，自動化每月 1,500 通訪談摘要與 170 件面談紀錄表，提升撰寫效率與品質一致性。',
          channel: '催收系統串接金腦 API',
          output: '7 大項結構化訪談摘要（負債原因、工作、收入、財產、家庭、支出、補件）與前置協商面談紀錄表'
        });
        return {
          history: ['triage', 'scenario', 'wwwww', 'start'],
          _pendingOutcome: 'out_propose', _activeScenarioKey: 'gen',
          choices: { triage: 'ai', scenario: ['gen'] },
          form: fm,
          users: [
            { unit: '債權管理部', role: '債務協商經辦', count: '20', task: '與客戶電話訪談、撰寫催收系統訪談摘要及前置協商面談紀錄表', freq: '每日', minutes: '', times: '' }
          ],
          workflowSteps: [
            { id: 's1', name: '客戶電話訪談', roles: ['債務協商經辦'], roleCustom: '', action: '與申請前置協商客戶進行電話訪談確認財務與家庭狀況', pain: '', frequency: '每月1,500通', system: 'Verint 錄音', isAiAssisted: false, aiHelp: '', manualWork: '經辦與客戶電話訪談' },
            { id: 's2', name: '撰寫訪談摘要於催收系統', roles: ['債務協商經辦'], roleCustom: '', action: '通話結束後人工整理 7 項重點摘要並登打至催收系統', pain: '案件量年增 50%，面談紀錄撰寫耗時且品質不一', frequency: '每月1,500通', system: '催收系統', isAiAssisted: true, aiHelp: '透過 ASR(Verint) ➔ 去敏 ➔ LLM(AOAI/金腦API) 自動擷取 7 大項摘要寫入催收系統', manualWork: '經辦快速確認摘要正確性' },
            { id: 's3', name: '產製前置協商面談紀錄表', roles: ['債務協商經辦'], roleCustom: '', action: '如本行為最大債權行，人工撰寫紙本面談紀錄表', pain: '實體文件人工整理與重複抄寫負荷沉重', frequency: '每月170件', system: '催收系統', isAiAssisted: true, aiHelp: '系統自動彙整經辦確認之摘要產出標準面談紀錄表', manualWork: '經辦覆核並歸檔' }
          ],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'total', totalPeriod: 'month', task: '債協通話訪談摘要撰寫（每月1,500通）', totalVolume: '1500', currentMinutes: '12', futureMinutes: '3' }),
            Object.assign(blankBenefit(), { calcMode: 'total', totalPeriod: 'month', task: '最大債權行面談紀錄表產製（每月170件）', totalVolume: '170', currentMinutes: '25', futureMinutes: '5' })
          ],
          systems: [{ name: '催收系統／Verint／金腦API', status: '既有', devType: '行內自建', vendor: '智金處', devCost: '' }],
          piiItems: [{ type: '客戶姓名、債務、收入與家庭財務個資', detail: '經由行內去敏機制處理後再由 AOAI 生成摘要' }]
        };
      }
    },

    case_10_gen_earnings: {
      category: 'gen',
      label: '#10 法說會財報助手',
      editNode: 'wwwww',
      resultNode: 'out_propose',
      build() {
        const fm = makeForm({
          projectName: '法說會財報助手',
          projectGoal: '以行內逐字稿、NLP 校正、OCR+LLM 與 RAG 整合 7 家同業法說會與財報分析，取代外部付費工具',
          division: '績管暨企劃部', dept: '績管系統科', section: '',
          useSameUnit: 'yes', hasPII: '無個資',
          benefit: '節省每年法說會資料整理約 1,344 小時及同業分析報告撰寫約 576 小時（共約 1,920 小時/年），並汰除外部付費工具。',
          channel: '行內法說會財報助手 Web 與 RAG 查詢介面',
          output: '校正後逐字稿摘要 Word、結構化財務數據 Excel 與同業分析簡報初稿'
        });
        return {
          history: ['triage', 'scenario', 'wwwww', 'start'],
          _pendingOutcome: 'out_propose', _activeScenarioKey: 'gen,km',
          choices: { triage: 'ai', scenario: ['gen', 'km'] },
          form: fm,
          users: [
            { unit: '績管暨企劃部', role: '財務規劃科', count: '7', task: '整理同業法說會資料與撰寫財務分析報告', freq: '每季', minutes: '', times: '' },
            { unit: '績管暨企劃部', role: '資產負債管理科', count: '3', task: '分析同業資產負債與利差數據', freq: '每季', minutes: '', times: '' },
            { unit: '績管暨企劃部', role: '績效數據科', count: '3', task: '彙整同業財務指標與績效對比', freq: '每季', minutes: '', times: '' },
            { unit: '績管暨企劃部', role: '績管系統科與投營科', count: '2', task: '系統工具維運與投資營管分析', freq: '每季', minutes: '', times: '' }
          ],
          workflowSteps: [
            { id: 's1', name: '收集法說會音檔與財報簡報', roles: ['財務規劃科'], roleCustom: '', action: '自公開資訊觀測站與 7 家同業官網收集每季法說會音檔、簡報與財報 PDF', pain: '需人工逐頁上傳解析法說會簡報與財報', frequency: '每季7家', system: '公開資訊觀測站', isAiAssisted: true, aiHelp: '使用行內 AI OCR+LLM 批次解析財報與簡報圖表數據', manualWork: '人員抽核關鍵財務數字' },
            { id: 's2', name: '法說會音檔轉逐字稿與校正', roles: ['財務規劃科'], roleCustom: '', action: '透過外部付費 STT 轉逐字稿並人工校正專業用詞與錯別字', pain: '依賴外部付費工具且人工校正專業詞彙耗時', frequency: '每季7家', system: '金控逐字稿平台', isAiAssisted: true, aiHelp: '改用金控逐字稿平台並透過 NLP 自動校正金融專有名詞與錯別字', manualWork: '人員快速覆核' },
            { id: 's3', name: '逐字稿摘要、入庫與同業分析報告', roles: ['財務規劃科', '資產負債管理科'], roleCustom: '', action: '人工摘要重點並撰寫同業分析簡報及歷史查詢', pain: '人工整理摘要與撰寫同業分析報告年耗 1,920 小時', frequency: '每季', system: 'RAG 資料庫', isAiAssisted: true, aiHelp: 'LLM 自動生成逐字稿摘要並匯入 RAG 與數據庫，輔助產製同業分析簡報', manualWork: '主管與經辦覆核分析觀點' }
          ],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'overall', overallPeriod: 'year', task: '每季 7 家同業法說會資料整理（1,344h/年）', currentHours: '1344', futureHours: '400' }),
            Object.assign(blankBenefit(), { calcMode: 'overall', overallPeriod: 'year', task: '同業分析報告撰寫（576h/年）', currentHours: '576', futureHours: '200' })
          ],
          systems: [{ name: '金控逐字稿平台／行內 RAG 資料庫', status: '既有', devType: '行內自建', vendor: '智金處', devCost: '' }],
          piiItems: []
        };
      }
    },

    case_14_gen_tmu_daily: {
      category: 'gen',
      label: '#14 TMU 客戶早報生成',
      editNode: 'wwwww',
      resultNode: 'out_propose',
      build() {
        const fm = makeForm({
          projectName: 'TMU客戶早報生成',
          projectGoal: '自動化彙整財經新聞並依模板產出三種版本客戶早報，確保每日 9:00 前準時寄送',
          division: '金市總處', dept: '金融行銷處', section: 'TMU',
          useSameUnit: 'yes', hasPII: '無個資',
          benefit: '縮短每日早報彙整作業時間（每日 30 分鐘，其中彙整 10 分鐘），確保 9:00 前穩定產出摘要、摘要加原文及全文三種版本。',
          channel: 'SharePoint 搭配內部早報生成平台',
          output: '三種版本客戶早報（重點摘要版、摘要加原文版、完整全文版）'
        });
        return {
          history: ['triage', 'scenario', 'wwwww', 'start'],
          _pendingOutcome: 'out_propose', _activeScenarioKey: 'gen',
          choices: { triage: 'ai', scenario: ['gen'] },
          form: fm,
          users: [
            { unit: '金融行銷處', role: 'TMO 行銷人員', count: '15', task: '每日早晨檢索財經新聞、挑選彙整並於 9:00 前寄送客戶早報', freq: '每日', minutes: '', times: '' }
          ],
          workflowSteps: [
            { id: 's1', name: '前置新聞來源整理上傳 SharePoint', roles: ['TMO 行銷人員'], roleCustom: '', action: '每日早晨自各財經媒體與研究報告檢索並挑選欲引用之最新新聞', pain: '來源分散且每日早晨時間緊迫，人工篩選剪貼易遺漏', frequency: '每日', system: 'SharePoint', isAiAssisted: true, aiHelp: '自動抓取指定新聞來源至 SharePoint 供 AI 彙整', manualWork: 'TMO 確認當日重點主題' },
            { id: 's2', name: '依模板生成三種版本客戶早報', roles: ['TMO 行銷人員'], roleCustom: '', action: '人工排版撰寫摘要、摘要加原文與全文三種早報格式', pain: '多版本重複排版費時，每日需趕在 9:00 前完成寄出', frequency: '每日', system: 'Email', isAiAssisted: true, aiHelp: 'AI 依固定模板一鍵生成三種版本早報草稿', manualWork: 'TMO 覆核內容後於 9:00 前寄送客戶' }
          ],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'per_person', task: '每日 TMU 客戶早報蒐集與彙整排版', peopleCount: '15', frequencyCount: '1', frequencyUnit: 'day', currentMinutes: '30', futureMinutes: '10' })
          ],
          systems: [{ name: 'SharePoint／Email', status: '既有', devType: '行內自建', vendor: '行內資訊單位', devCost: '' }],
          piiItems: []
        };
      }
    },

    case_15_gen_tmo_topic: {
      category: 'gen',
      label: '#15 TMO 客戶主題式報告彙整',
      editNode: 'wwwww',
      resultNode: 'out_propose',
      build() {
        const fm = makeForm({
          projectName: 'TMO客戶主題式報告彙整',
          projectGoal: '以統一語意搜尋取代跨信件、金控經研處與 Bloomberg 人工檢索，加速客戶主題式報告產出',
          division: '金市總處', dept: '金融行銷處', section: 'TMO',
          useSameUnit: 'yes', hasPII: '無個資',
          benefit: '大幅縮短每次主題式報告作業時間（現行每次 2–4 小時，其中資料檢索約 40 分鐘），提升客戶即時回應速度。',
          channel: '統一語意檢索與報告彙整平台',
          output: '依客戶命題彙整之主題式研究報告初稿（附報告來源）'
        });
        return {
          history: ['triage', 'scenario', 'wwwww', 'start'],
          _pendingOutcome: 'out_propose', _activeScenarioKey: 'gen,km',
          choices: { triage: 'ai', scenario: ['gen', 'km'] },
          form: fm,
          users: [
            { unit: '金融行銷處', role: 'TMO 行銷人員', count: '15', task: '依客戶命題蒐集投研與總經報告並彙整寄出主題式報告', freq: '每週', minutes: '', times: '' }
          ],
          workflowSteps: [
            { id: 's1', name: '跨來源人工檢索研究報告', roles: ['TMO 行銷人員'], roleCustom: '', action: '逐一於 Email（投研部報告）、金控經研處官網及 Bloomberg 搜尋最新報告', pain: '知識無統一查找位置，跨平台搜尋附件並剪貼耗時約 40 分鐘/次', frequency: '每週', system: 'Email／經研處／Bloomberg', isAiAssisted: true, aiHelp: '於統一介面以語意搜尋取代關鍵字跨平台人工蒐集', manualWork: 'TMO 挑選適用報告來源' },
            { id: 's2', name: '確認內文並彙整主題式報告', roles: ['TMO 行銷人員'], roleCustom: '', action: '逐一閱讀確認內文是否符合客戶命題，人工整理彙整後寄出', pain: '報告篇幅長，人工比對命題並彙整每次耗時 2–4 小時', frequency: '每週', system: 'Office／Email', isAiAssisted: true, aiHelp: 'AI 依客戶命題自動萃取引述重點並產出報告初稿', manualWork: 'TMO 覆核內容後寄給客戶' }
          ],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'per_person', task: '客戶主題式報告檢索與彙整（原2-4小時/次）', peopleCount: '15', frequencyCount: '8', frequencyUnit: 'month', currentMinutes: '180', futureMinutes: '60' })
          ],
          systems: [{ name: '投研報告庫／金控經研處網站', status: '既有', devType: '行內自建', vendor: '智金處', devCost: '' }],
          piiItems: []
        };
      }
    },

    /* ================= 4. 一般案：檢核／比對／自動化（5 案） ================= */
    case_02_chk_acct_voucher: {
      category: 'chk',
      label: '#02 憑證掃描分類（會計部）',
      editNode: 'wwwww',
      resultNode: 'out_propose',
      build() {
        const fm = makeForm({
          projectName: '差旅憑證掃描分類自動化',
          projectGoal: '透過 AI OCR+LLM 自動解析國外出差憑證並依城市與費用類別歸類，免除同仁逐筆登打',
          division: '會計部', dept: '費用審核科', section: '',
          useSameUnit: 'all', hasPII: '有個資',
          benefit: '全行 2025 年共 365 筆國外差旅核銷（每筆約 6 張憑證，原逐筆登打 0.5h ＋ 分類 0.5h），自動化大幅省時並降低歸類錯誤。',
          channel: '速 Pay 系統串接 AI OCR+LLM',
          output: '自動帶入憑證編號、公司、金額與地點／費用分類之請款明細'
        });
        return {
          history: ['triage', 'scenario', 'wwwww', 'start'],
          _pendingOutcome: 'out_propose', _activeScenarioKey: 'ocr,check',
          choices: { triage: 'ai', scenario: ['ocr', 'check'] },
          form: fm,
          users: [
            { unit: '全行各單位', role: '國外出差同仁', count: '250', task: '於速 Pay 上傳差旅憑證、登打明細並依地點與費用類別歸類', freq: '每月', minutes: '', times: '' },
            { unit: '會計部', role: '費用核銷審核同仁', count: '10', task: '依國外出差準則檢核限額、重複申請風險與簽核', freq: '每日', minutes: '', times: '' }
          ],
          workflowSteps: [
            { id: 's1', name: '速Pay提出申請並上傳憑證', roles: ['國外出差同仁'], roleCustom: '', action: '出差同仁於速 Pay 提交出差申請並逐筆上傳發票、收據等憑證附件', pain: '逐張上傳與命名歸檔繁瑣', frequency: '每年365筆', system: '速Pay系統', isAiAssisted: true, aiHelp: '上傳憑證後透過 AI OCR+LLM 解析資料並自動歸檔憑證附件', manualWork: '其餘非憑證附件人工上傳' },
            { id: 's2', name: '登打憑證項目與費用歸類', roles: ['國外出差同仁'], roleCustom: '', action: '逐筆登打憑證編號、公司、金額並依出差城市與住宿／膳費／交通分類（每筆各約 0.5h）', pain: '逐筆登打與依各國城市職等限額歸類耗時（合計 1 小時/筆）且易填錯', frequency: '每年365筆', system: '速Pay系統', isAiAssisted: true, aiHelp: '自動產生憑證項目與請款明細（地點、費用類別、明細金額）', manualWork: '同仁檢視調整並補齊必要欄位' },
            { id: 's3', name: '膳雜費試算與審核送簽', roles: ['費用核銷審核同仁'], roleCustom: '', action: '人工計算膳雜費並由系統檢核重複憑證後呈送主管簽核', pain: '膳雜費需人工對照日額標準計算', frequency: '每年365筆', system: '速Pay系統', isAiAssisted: true, aiHelp: '系統內新增膳雜費試算功能並銜接既有內規檢核', manualWork: '會計部覆核異常項目' }
          ],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'total', totalPeriod: 'year', task: '國外差旅憑證登打與分類（365筆/年）', totalVolume: '365', currentMinutes: '60', futureMinutes: '12' })
          ],
          systems: [{ name: '速Pay系統', status: '既有', devType: '行內自建', vendor: '資訊處', devCost: '' }],
          piiItems: [{ type: '部分機票與住宿憑證含同仁姓名與護照資訊', detail: '僅於行內環境解析不外傳' }]
        };
      }
    },

    case_11_chk_contract: {
      category: 'chk',
      label: '#11 採購合約條款比對',
      editNode: 'wwwww',
      resultNode: 'out_propose',
      build() {
        const fm = makeForm({
          projectName: '採購合約條款比對',
          projectGoal: '由 LLM 比對採購合約與應記載條款指引差異並提供修訂建議，加速實質與形式審查',
          division: '法律事務部', dept: '合約審議科', section: '',
          useSameUnit: 'no',
          useUnits: [{ division: '全行各單位', dept: '需求單位承辦（PoC後開放全行）', testerName: '法律事務部窗口' }],
          hasSys: '無', hasPII: '無個資',
          benefit: '量化效益合計約 1.5 FTE（實質審查 300 件省 3h/件＝0.6 FTE；形式審查 600 件省 2.5h/件＝0.9 FTE），並降低契約法律風險。',
          channel: '行內合約審查 AI 輔助平台',
          output: '合約條款與指引差異清單及建議修訂文字'
        });
        return {
          history: ['triage', 'scenario', 'wwwww', 'start'],
          _pendingOutcome: 'out_propose', _activeScenarioKey: 'check',
          choices: { triage: 'ai', scenario: ['check'] },
          form: fm,
          users: [
            { unit: '法律事務部', role: '法務審查同仁(含主管)', count: '15', task: '辦理採購合約實質審查（約 300 件/年，4 小時以上/份）', freq: '每日', minutes: '', times: '' },
            { unit: '全行各單位', role: '需求單位承辦', count: '100', task: '辦理採購合約形式審查（約 600 件/年，約 3 小時/份）並上簽', freq: '每週', minutes: '', times: '' }
          ],
          workflowEntryBranch: {
            kind: 'condition', condition: '採購合約審議類型（年約900件）',
            paths: [
              {
                label: '法務：實質審查(300件)', endsFlow: true,
                steps: [
                  { id: 'eb_a1', name: '檢視合約條款是否符合指引', action: '法務人員逐條比對採購合約與應記載條款指引', pain: '逐一人工校對耗時 4 小時以上/份', frequency: '每年300件', system: 'Word／合約系統', isAiAssisted: true, aiHelp: 'LLM 自動比對條款差異並提供修訂建議', manualWork: '法務人員依建議審閱並覆核' },
                  { id: 'eb_a2', name: '修訂合約並回覆議約', action: '依據指引修訂合約內容後回覆需求單位議約', pain: '', frequency: '每年300件', system: 'Email', isAiAssisted: false, aiHelp: '', manualWork: '法務主管覆核後回覆' }
                ]
              },
              {
                label: '需求單位：形式審查(600件)', endsFlow: true,
                steps: [
                  { id: 'eb_b1', name: '需求單位逐條核對指引', action: '需求單位逐一檢視合約條款是否符合標準指引', pain: '非法律背景逐條校對耗時約 3 小時/份', frequency: '每年600件', system: 'Word', isAiAssisted: true, aiHelp: 'LLM 協助比對條款差異並提供調整建議', manualWork: '需求單位依建議調整並由主管覆核' },
                  { id: 'eb_b2', name: '確認符合指引後上簽', action: '確認條款合規後提交內部簽核', pain: '', frequency: '每年600件', system: '簽核系統', isAiAssisted: false, aiHelp: '', manualWork: '覆核人員審閱決行' }
                ]
              }
            ]
          },
          workflowSteps: [],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'total', totalPeriod: 'year', task: '法務實質審查（300件/年，省3h/件）', totalVolume: '300', currentMinutes: '240', futureMinutes: '60' }),
            Object.assign(blankBenefit(), { calcMode: 'total', totalPeriod: 'year', task: '需求單位形式審查（600件/年，省2.5h/件）', totalVolume: '600', currentMinutes: '180', futureMinutes: '30' })
          ],
          systems: [], piiItems: []
        };
      }
    },

    case_12_chk_ad_design: {
      category: 'chk',
      label: '#12 廣宣設計與檢核優化',
      editNode: 'wwwww',
      resultNode: 'out_propose',
      build() {
        const fm = makeForm({
          projectName: '廣宣設計與檢核優化',
          projectGoal: '透過 Copilot Studio 選圖、Figma 模板生成與 LLM 模擬 TA 檢核，提升每年 1,800 案廣宣效率',
          division: '品牌永續部', dept: '廣宣設計科', section: '',
          useSameUnit: 'no',
          useUnits: [{ division: '各商品單位', dept: '商品 PM（109 人）', testerName: '廣宣設計科窗口' }],
          hasSys: '架設或串接現有系統', hasPII: '無個資',
          benefit: '預估每年節省 2,880 小時（約 1.7–1.79 FTE，每案省 1.6 小時 × 年約 1,800 案），大幅舒緩 6 位設計同仁滿載負荷。',
          channel: 'M365 Copilot Studio ＋ Figma 模板平台',
          output: '自動選圖素材、套版產出之 eDM／網頁稿件與 LLM 模擬 TA 合規檢核報告'
        });
        return {
          history: ['triage', 'scenario', 'wwwww', 'start'],
          _pendingOutcome: 'out_propose', _activeScenarioKey: 'gen,check',
          choices: { triage: 'ai', scenario: ['gen', 'check'] },
          form: fm,
          users: [
            { unit: '品牌永續部', role: '廣宣設計同仁', count: '6', task: '從自有圖庫選圖、依規範設計 eDM 與一頁式網頁並與 PM 討論修改', freq: '每日', minutes: '', times: '' },
            { unit: '各商品單位', role: '商品PM', count: '109', task: '提出設計需求、確認 TA 偏好並執行廣宣裁決流程', freq: '每週', minutes: '', times: '' }
          ],
          workflowSteps: [
            { id: 's1', name: '需求提案與圖庫選圖', roles: ['商品PM', '廣宣設計同仁'], roleCustom: '', action: 'PM 提出設計需求，設計同仁人工從自有圖庫翻找合適素材', pain: '圖庫龐大，人工逐張選圖耗時且反覆確認風格', frequency: '年約1,800案', system: 'M365／自有圖庫', isAiAssisted: true, aiHelp: '品牌透過 M365 圖庫貼標，PM 透過 Copilot Studio Agent 快速選圖', manualWork: '設計同仁確認視覺風格' },
            { id: 's2', name: 'eDM與網頁版面設計', roles: ['廣宣設計同仁'], roleCustom: '', action: '設計同仁人工依規範製作平面 eDM 與一頁式網頁', pain: '客製化案件量大（6 人年處理 1,800 案），人工排版滿載', frequency: '年約1,800案', system: 'Figma', isAiAssisted: true, aiHelp: 'PM 使用設計同仁建置之 Figma 模板產出 eDM 圖檔或網頁版型', manualWork: '特殊客製案由設計同仁微調' },
            { id: 's3', name: 'TA偏好檢核與廣裁核准', roles: ['商品PM'], roleCustom: '', action: 'PM 與設計討論是否符合 TA 偏好及規範後提交廣裁流程', pain: '人工檢核主觀且反覆來回修改', frequency: '年約1,800案', system: 'Figma／廣裁系統', isAiAssisted: true, aiHelp: 'LLM 模擬目標客群檢核是否符合 TA 偏好與規範', manualWork: 'PM 確認後提單跑廣裁流程' }
          ],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'total', totalPeriod: 'year', task: '廣宣選圖、設計與檢核作業（1,800案/年，每案省1.6小時）', totalVolume: '1800', currentMinutes: '384', futureMinutes: '288' })
          ],
          systems: [{ name: 'M365 Copilot Studio／Figma', status: '既有', devType: '外部廠商開發', vendor: '微軟／Figma', devCost: '' }],
          piiItems: []
        };
      }
    },

    case_13_chk_welfare: {
      category: 'chk',
      label: '#13 彈性福利檢核作業',
      editNode: 'wwwww',
      resultNode: 'out_propose',
      build() {
        const fm = makeForm({
          projectName: '彈性福利檢核作業',
          projectGoal: '以 AI OCR 解析單據搭配檢核規則與 RPA 通知，從人工抽查 100 筆升級為全行全量檢核',
          division: '人力資源部', dept: '薪酬管理科', section: '',
          useSameUnit: 'yes', hasPII: '有個資',
          benefit: '現行僅抽查 100 筆（耗時 2 小時），若人工全量逐筆查需約 180 小時；導入 AI OCR＋自動化檢核可達成全量合規把關並自動通知補件。',
          channel: '彈性福利系統串接 AI OCR 與 RPA 通知',
          output: '全量單據合規檢核表（單據類型、金額上限、福委會統編）與自動補件通知信'
        });
        return {
          history: ['triage', 'scenario', 'wwwww', 'start'],
          _pendingOutcome: 'out_propose', _activeScenarioKey: 'ocr,check',
          choices: { triage: 'ai', scenario: ['ocr', 'check'] },
          form: fm,
          users: [
            { unit: '人力資源部', role: '薪酬管理科經辦', count: '4', task: '於 10 月辦理全行彈性福利申請單據合規性檢核與通知補件', freq: '每年', minutes: '', times: '' }
          ],
          workflowSteps: [
            { id: 's1', name: '全行同仁線上提交單據', roles: ['薪酬管理科經辦'], roleCustom: '', action: '全行同仁線上填報彈性福利並上傳發票／收據單據', pain: '', frequency: '每年10月', system: '彈性福利系統', isAiAssisted: false, aiHelp: '', manualWork: '同仁自行線上送件' },
            { id: 's2', name: '抽樣檢核單據合規性', roles: ['薪酬管理科經辦'], roleCustom: '', action: '經辦人工抽樣 100 筆檢核單據類型、金額上限與福委會統編', pain: '全行人數眾多僅能抽查無法全面把關，若逐筆全查需 180 小時', frequency: '每年10月', system: '彈性福利系統／Excel', isAiAssisted: true, aiHelp: 'AI OCR 全量擷取憑證欄位並透過規則公式自動比對合規性', manualWork: '經辦僅複核 AI 標記之異常單據' },
            { id: 's3', name: '通知不合規同仁補件', roles: ['薪酬管理科經辦'], roleCustom: '', action: '逐筆發信通知抽查異常之同仁重新補件', pain: '人工逐筆整理名單與寄信繁瑣', frequency: '每年10月', system: 'Email／RPA', isAiAssisted: true, aiHelp: '透過 RPA 依異常清單自動發送補件通知信', manualWork: '經辦追蹤補件完成狀態' }
          ],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'overall', overallPeriod: 'year', task: '彈性福利全量單據檢核（相較人工逐筆全查估算 180h）', currentHours: '180', futureHours: '12' })
          ],
          systems: [{ name: '彈性福利系統／RPA', status: '既有', devType: '行內自建', vendor: '人資資訊科', devCost: '' }],
          piiItems: [{ type: '同仁姓名、員工編號與福利單據資料', detail: '僅限人資授權人員於行內系統檢視' }]
        };
      }
    },

    case_17_chk_loan_web: {
      category: 'chk',
      label: '#17 房信貸外網查詢自動化',
      editNode: 'wwwww',
      resultNode: 'out_propose',
      build() {
        const fm = makeForm({
          projectName: '房信貸外網查詢自動化',
          projectGoal: '自動化個金房信貸進件之 4 大外部網站查詢、截圖上傳與任職公司行業別判定，節省東光委外按件費用',
          division: '消金作業服務部', dept: '進件查核科', section: '',
          useSameUnit: 'yes', hasPII: '有個資',
          outsourceLabel: '東光委外人員按件計酬費用節省', outsourceUnitCost: '15', outsourceMonthlyCases: '4500',
          benefit: '房貸每案節省外網查詢約 160 秒、信貸每案約 90 秒，大幅降低東光委外按件計酬支出並加速後送個金徵審時效。',
          channel: '個金徵審系統整合自動發查與截圖模組',
          output: '4 大外部網站查詢結果截圖自動歸檔與建議客戶任職公司行業別代碼'
        });
        return {
          history: ['triage', 'scenario', 'wwwww', 'start'],
          _pendingOutcome: 'out_propose', _activeScenarioKey: 'check',
          choices: { triage: 'ai', scenario: ['check'] },
          form: fm,
          users: [
            { unit: '消金作業服務部', role: '東光委外查詢人員', count: '25', task: '於徵審系統辦理房信貸進件外網查詢、截圖上傳與公司行業別確認', freq: '每日', minutes: '', times: '' },
            { unit: '個金徵審處', role: '徵審人員', count: '40', task: '接收備齊之外網查核資料進行授信審查', freq: '每日', minutes: '', times: '' }
          ],
          workflowSteps: [
            { id: 's1', name: '4大外部網站查詢與截圖上傳', roles: ['東光委外查詢人員'], roleCustom: '', action: '逐案至財政部公司資料、中華黃頁、居留證及商工登記 4 網站輸入查詢並截圖上傳', pain: '重複機械式查詢與截圖耗時（房貸 160 秒/案、信貸 90 秒/案），委外按件成本高', frequency: '每日', system: '個金徵審系統', isAiAssisted: true, aiHelp: '自動化發查 4 大外部網站並自動擷取畫面截圖上傳歸檔', manualWork: '查無資料或異常件由人員覆核' },
            { id: 's2', name: '判定客戶任職公司行業別', roles: ['東光委外查詢人員'], roleCustom: '', action: '查詢 104、1111 人力銀行及經濟部商工登記後人工選取客戶公司所屬行業別', pain: '跨人力銀行網站人工判讀公司業務與對照行業代碼耗時且易有判讀差異', frequency: '每日', system: '個金徵審系統', isAiAssisted: true, aiHelp: 'AI 彙整外網公開公司簡介並自動推薦對應行業別代碼', manualWork: '人員確認後送個金徵審審查' }
          ],
          benefits: [
            Object.assign(blankBenefit(), { calcMode: 'total', totalPeriod: 'month', task: '房信貸進件外網查詢與行業別判定', totalVolume: '4500', currentMinutes: '3.5', futureMinutes: '0.5' })
          ],
          systems: [{ name: '個金徵審系統', status: '既有', devType: '行內自建', vendor: '個金系統科', devCost: '' }],
          piiItems: [{ type: '申請人居留證與任職公司資訊', detail: '限於行內徵審系統授權操作' }]
        };
      }
    }
  };
};
