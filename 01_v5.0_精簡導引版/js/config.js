/*
 * AI專案提案導引 — 流程設定檔 (版次: 2026/07 模版標準)
 * ------------------------------------------------------------
 * 1. 移除 PMO，僅保留 PM 與 TPM
 * 2. 移除所有頁面「依據：簡報出處」
 * 3. 專案基本資料新增「使用單位」與「驗測窗口」（支援跨單位代提與驗測對接）
 * 4. 刪除「您的角色」欄位
 * 5. Step 1 大分流簡化為 5 項直觀大類，搭配非 AI 直接轉介洽詢窗口與輔助問答（P1-1～P1-5）
 * 6. Step 3 填寫需求與效益（一般案、OCR、KM2.0）、Step 4 專案名稱與聯絡窗口（P4-1）、Step 5 查看結果與下載（P5-O*）
 * 7. 支援案件命名規則精準提示與範例展開
 * 8. 知識檢索流程：純知識檢索 ➔ FAQ/非 FAQ ➔ 公開性或資料來源 ➔ 富幫手轉 IT，或 KM1.0/KM2.0 通用型／專用型提案
 */
window.FLOW = {
  meta: {
    title: 'AI專案提案導引',
    org: '智能金融處 智能應用科',
    version: 'v5.0.15（2026/12/08）',
    fteBase: 1612.8, // 6.4h/日 × 21日/月 × 12月
    fteBaseText: '6.4h/日 × 21日/月 × 12月 = 1612.8h/年',
    fteUrl: ''
  },

  /* 功能開關（若需快速還原為無分支版本，將 enableWorkflowBranch 改為 false 即可） */
  features: {
    enableWorkflowBranch: true,
    maxBranchPaths: 3
  },

  /* 各窗口信箱集中設定（日後確認信箱後直接填入即可，留空時開啟 Outlook 會保留收件人空白供手動填入） */
  contacts: {
    aiIntake: '',       // 智能金融處收件／提案回報窗口（P5-1 結果頁回報用）
    predModel: '',      // 數據預測與評分模型窗口（數據科學處／風險管理部）
    itRpa: '',          // 固定規則／RPA／一般系統開發窗口（資訊總部 IT）
    dsBi: '',           // 數據報表與儀表板窗口（數據科學處）
    copilotOwner: '',   // Copilot 自主開發備查窗口（處部 AI 主責單位）
    feedbackOwner: ''   // 網站卡關與問題回報窗口（側欄「填寫卡關？回報問題」用）
  },

  /* 未來內網擴充接口預留（目前為純靜態網頁，皆留空；未來接軌 Power Automate 或內網 API 時填入 URL 即可啟用） */
  integrations: {
    referralWebhookUrl: '',        // P1-1 非 AI 需求轉介背景寄送
    proposalReportWebhookUrl: '',  // P5-1 下載／檢視提案時背景同步回傳與通知
    feedbackWebhookUrl: '',        // 側欄卡關問題回報背景寫入
    telemetryBeaconUrl: '',        // 匿名頁面停留與流失漏斗追蹤
    existingProjectsApiUrl: ''     // P4-1 既有專案名稱即時查表 API
  },

  /* 案件命名規則（依據 案件命名規則.pptx） */
  naming: {
    formula: '使用部門或使用對象（職務、角色）＋ AI應用業務場景或解決方案（產品名稱）',
    maxLen: 10,
    note: '字數建議小於10字，避免使用「小幫手、幫手、助手」等包裝性模糊用詞。',
    chips: [
      '員工內部知識檢索',
      '分行人員內部知識檢索',
      '個金徵審外網情蒐',
      '新興RM徵信報告生成',
      '文字客服人員回覆生成',
      '自助客戶文字語意理解',
      '催收人員語音擷取摘要'
    ],
    selfCheck: [
      '名稱是否易與其他單位重複？',
      '名稱是否直覺、一目了然？',
      '應用場景是否細緻到精確層次？',
      '使用對象可一眼看出與其有關？'
    ],
    examples: [
      { before: '富邦知識檢索引擎', user: '全體員工', after: '員工內部知識檢索' },
      { before: '富幫手', user: '全體員工', after: '員工內部知識檢索' },
      { before: '分行小邦手', user: '分行+臨櫃人員', after: '分行人員內部知識檢索' },
      { before: '個金徵審外網資訊蒐整助手', user: '風管徵審人員', after: '個金徵審外網情蒐' },
      { before: '新興徵信報告', user: '新興+RM', after: '新興RM徵信報告生成' },
      { before: '真人文字客服LLM文字生成', user: '文字客服人員', after: '文字客服人員回覆生成' },
      { before: '數位客服邦尼語意理解POC', user: '自助型客戶', after: '自助客戶文字語意理解' },
      { before: '語音資料結構化', user: '催收人員', after: '催收人員語音擷取摘要' }
    ]
  },

  stages: ['判斷是否適合 AI', '選擇 AI 應用場景', '填寫需求與效益', '填寫聯絡資訊', '查看結果並下載 PPT'],

  start: 'triage',

  nodes: {
    /* ---------------- Step 4 填寫聯絡資訊（產出提案前填寫） ---------------- */
    start: {
      type: 'form',
      stage: 3,
      title: '最後一步：專案名稱與聯絡窗口',
      desc: '填完即可下載提案簡報。',
      nextLabel: '完成填寫，查看結果與下載 →',
      fields: [
        { key: 'division', label: '提案總處 / 總部', required: true, placeholder: '例：作業服務總部' },
        { key: 'dept', label: '提案處 / 部', required: true, placeholder: '例：信託業務處' },
        { key: 'section', label: '提案科別', required: true, placeholder: '例：信託作業科' },
        { key: 'name', label: '提案窗口姓名', required: true, placeholder: '例：王小明' },
        { key: 'ext', label: '提案窗口電話／分機', required: true, placeholder: '例：12345' },
        {
          key: 'useSameUnit', label: '使用單位是否同提案單位？', type: 'radio', required: true,
          options: ['使用單位同提案單位', '代表其他使用單位提案（另填使用單位與驗測窗口）']
        },
        { key: 'useDivision', label: '使用總處 / 總部', placeholder: '例：個人金融總處' },
        { key: 'useDept', label: '使用處 / 部', placeholder: '例：個金徵審處' },
        { key: 'useTesterName', label: '預計驗測人員類別', placeholder: '例：RM、ARM' },
        {
          key: 'projectName', label: '專案名稱（暫定）', required: true,
          placeholder: '例：信託作業人員謄本辨識、金市TMO早報生成'
        }
      ],
      next: null
    },

    /* ---------------- Step 1 分流 ---------------- */
    triage: {
      type: 'choice',
      stage: 0,
      title: '您想改善哪一類工作？',
      desc: '選最接近的方向；不確定可選下方協助判斷。',
      existingTool: {
        title: '會議錄音轉逐字稿（已有現成工具）',
        desc: '可直接用「金控逐字稿平台」，免提案：',
        items: [
          '路徑：EIP 首頁 → 共用系統連結 → 逐字稿生成平台（個人 EIP 帳號登入）',
          '限制：單次最多 5 份音檔，勿上傳機敏或個資音檔'
        ]
      },
      options: [
        {
          id: 'ai', icon: '',
          label: '我需要 AI 協助',
          desc: '掃描辨識表單/證件欄位 → 文件辨識 OCR；查規章/手冊/FAQ → 知識檢索；早報生成/合約比對/外網情蒐等複合流程 → 一般專案（由智金處評估）',
          group: '可由本系統繼續引導',
          set: { isAI: '是' },
          next: 'scenario'
        },
        {
          id: 'pred', icon: '',
          label: '數據預測與評分模型',
          desc: '行銷推薦、流失預測 → 數據科學處；信用風險、詐欺／洗錢預警 → 風險管理部',
          example: '行銷推薦模型、流失預測、信用評分模型、詐欺／洗錢預警模型',
          group: '其他需求請直接洽詢對應單位',
          directHint: '推薦／預測、信用評分、詐欺或洗錢預警',
          owner: '數據科學處 ／ 風險管理部',
          disabled: true
        },
        {
          id: 'rule_sys', icon: '',
          label: '固定規則作業、一般系統開發或報表視覺化',
          desc: 'RPA、爬蟲、系統串接、Teams 通知 → 資訊總部 IT；統計報表、儀表板 → 數據科學處',
          example: '公文自動分派 (RPA)、排程下載、Teams 機器人通知、PowerBI 報表',
          group: '其他需求請直接洽詢對應單位',
          directHint: 'RPA、爬蟲、系統串接、報表或儀表板',
          owner: '資訊總部 IT ／ 數據科學處',
          disabled: true
        },
        {
          id: 'copilot', icon: '',
          label: '使用單位自主開發（Copilot 小工具）',
          desc: '自行製作個人助手或部門共用小工具，由使用單位自主開發並向處部 AI 主責單位備查。',
          example: '會議排程助手、Excel 資料處理小助手',
          group: '其他需求請直接洽詢對應單位',
          directHint: '自行用 Copilot 製作個人或部門小工具',
          owner: '處部 AI 主責單位',
          disabled: true
        },
        {
          id: 'unsure', icon: '',
          label: '我不確定，請協助判斷',
          desc: '回答幾個是非題，幫您確認適不適合用 AI 與對應窗口',
          group: '可由本系統繼續引導',
          next: 'unsure1'
        }
      ]
    },

    /* ---- 輔助問答 ---- */
    unsure1: {
      type: 'form',
      stage: 0,
      title: '輔助判斷 1/4：AI 要負責的是哪一段？',
      desc: '需求範圍很大時，AI 往往只是其中一小段。請具體寫出「希望 AI 做什麼」。',
      fields: [
        {
          key: 'aiPart', label: '希望 AI 負責的工作', type: 'textarea', required: true, minLen: 10,
          placeholder: '例：把紙本權狀上的 35 個欄位辨識出來，轉成 Excel；而不是「整個作業流程交給 AI」'
        }
      ],
      next: 'unsure2'
    },
    unsure2: {
      type: 'choice',
      stage: 0,
      title: '輔助判斷 2/4：這段工作的規則是否固定？',
      desc: '資料來源、格式與步驟都固定，可以寫成「如果…就…」的明確規則嗎？',
      options: [
        { id: 'y', label: '是，規則固定、格式固定', desc: '→ 屬於 RPA／流程自動化，將轉介「資訊總部（IT）」', set: { aiType: '流程自動化（RPA / Rule Base）', isAI: '否', fastTrack: 'rpa' }, next: 'out_it_rpa' },
        { id: 'n', label: '否，需要判斷、理解或內容變化大', desc: '→ 繼續下一題', next: 'unsure3' }
      ]
    },
    unsure3: {
      type: 'choice',
      stage: 0,
      title: '輔助判斷 3/4：是否需要「理解」或「產生」內容？',
      desc: '例如：閱讀理解文件、判斷語意、產生摘要或回覆、辨識圖片 / 文字 / 語音。',
      options: [
        { id: 'y', label: '是，需要閱讀理解、判斷、生成或辨識', desc: '→ 前往「AI 場景選擇」挑選最接近的任務', set: { aiType: 'AI 應用（由場景判定）', isAI: '是' }, next: 'scenario' },
        { id: 'n', label: '否', desc: '→ 繼續下一題', next: 'unsure4' }
      ]
    },
    unsure4: {
      type: 'choice',
      stage: 0,
      title: '輔助判斷 4/4：主要產出是數字報表或圖表嗎？',
      options: [
        { id: 'y', label: '是，主要是統計、報表或儀表板', desc: '→ 屬於 BI／數據視覺化，將轉介「數據科學處」', set: { aiType: '數據分析與視覺化', isAI: '否', fastTrack: 'bi' }, next: 'out_ds_bi' },
        { id: 'n', label: '否 / 仍不確定', desc: '→ 建議先洽「處部 AI 主責單位」初步討論', next: 'out_contact' }
      ]
    },

    /* ---------------- Step 2 場景地圖 ---------------- */
    scenario: {
      type: 'choice',
      stage: 1,
      layout: 'grid',
      title: '希望 AI 幫您完成什麼任務？',
      desc: '可單選或複選（單選「找答案」或「讀欄位」可走快速通道）。',
      options: [
        { id: 'km', icon: '', label: '從文件找答案', sublabel: '知識檢索 · ⚡ 快速通道', desc: '從 EIP 文件庫、銀行知識庫、特定文件中查詢答案並附上來源', example: '內規與作業手冊查詢', moreExample: '產品知識檢索、授信規範問答、FAQ 引導', set: { scenario: '01知識檢索', scenarioCode: '01' }, next: 'km1' },
        { id: 'ocr', icon: '', label: '讀取文件欄位', sublabel: '文件辨識 OCR · ⚡ 快速通道', desc: '辨識紙本、掃描檔或圖片中的文字與欄位', example: '徵信文件、謄本欄位擷取', moreExample: '表單自動登打、發票憑證、身分證件擷取', set: { scenario: '05文件辨識', scenarioCode: '05', ocrProposalType: '快速驗測', route: '文件辨識 (快速驗測申請)' }, next: 'ocr' },
        { id: 'gen', icon: '', label: '撰寫摘要或內容', sublabel: '內容生成', desc: '依輸入資料產生摘要、報告草稿或圖片', example: '會議摘要、報告草擬', moreExample: '早報整理、客訴回覆草擬、行銷文案', set: { scenario: '02內容生成', scenarioCode: '02', route: 'PoC 驗測' }, next: 'wwwww' },
        { id: 'answer', icon: '', label: '回答使用者問題', sublabel: '智能應答', desc: '即時理解提問並回覆，必要時轉真人', example: '數位客服、常見問答', moreExample: '行內作業問答機器人、客戶自助引導', set: { scenario: '06智能應答', scenarioCode: '06', route: 'PoC 驗測' }, next: 'wwwww' },
        { id: 'check', icon: '', label: '比對與檢查差異', sublabel: '分析檢核', desc: '比對多份內容，找出差異、遺漏或合規風險', example: '合約條文比對與檢核', moreExample: '通話品質檢查、憑證合規審驗、版本比對', set: { scenario: '03分析檢核', scenarioCode: '03', route: 'PoC 驗測' }, next: 'wwwww' },
        { id: 'roleplay', icon: '', label: '模擬對話與陪練', sublabel: '對練機器人', desc: 'AI 扮演客戶或對手進行情境演練並回饋', example: '業務話術與銷售演練', moreExample: '新進客服情境訓練、客訴應對模擬', set: { scenario: '04對練機器人', scenarioCode: '04', route: '驗測後導入' }, next: 'wwwww' },
        { id: 'call', icon: '', label: '自動外撥通知與照會', sublabel: '智能外撥 · ⚡ 專責窗口', desc: '由 AI 主動撥打電話進行通知、提醒或行銷', example: '開卡逾期自動照會', moreExample: '信貸電話行銷、繳款或續約到期提醒', set: { scenario: '07智能外撥', scenarioCode: '07', route: '洽作服總部（快速進件）', fastTrack: 'call' }, next: 'out_call' },
        { id: 'data', icon: '', label: '用白話查詢統計數據', sublabel: '數據查找', desc: '用日常語言直接查詢與彙整系統營運數據', example: '業務指標語意查詢', moreExample: '日常業績查詢、跨維度營運數據彙整', set: { scenario: '08數據查找', scenarioCode: '08', route: 'PoC 驗測' }, next: 'wwwww' },
        { id: 'unknown', icon: '', label: '找不到 / 不確定', sublabel: '進入諮詢流程', desc: '引導聯繫專責窗口共同討論', set: { scenario: '無法歸類' }, next: 'out_contact_ai' }
      ]
    },

    /* ---------------- Step 3 既有/快速方案：知識檢索與文件辨識專屬分流 ---------------- */
    /* 3-1 知識檢索分支（單頁漸進展開整合版） */
    km1: {
      type: 'km_eval',
      stage: 2,
      pageId: 'P3-KM1',
      title: '知識檢索評估（KM2.0）',
      desc: '回答 3 題，系統自動判斷適合的方案。',
      next: 'km_benefit'
    },
    /* 舊版單題節點保留供歷史草稿相容 */
    km1_legacy: {
      type: 'choice',
      stage: 2,
      title: '知識檢索 1/4：請先檢視需求是否為單純「知識檢索」',
      desc: '請確認需求只是從文件或知識庫取得相關內容，不包含數據分析、計算、預測或跨系統執行。',
      options: [
        {
          id: 'y', label: '是，只需要知識檢索',
          desc: '例如對內規、手冊、FAQ 或文件內容進行知識檢索',
          set: { kmScope: '純知識檢索' }, next: 'km2'
        },
        {
          id: 'n', label: '否，知識檢索後還需要數據分析或其他處理',
          desc: '這屬於非純知識檢索的複合型 AI 需求',
          set: { kmType: '非純知識檢索', route: 'AI 專案需求評估' }, next: 'wwwww'
        }
      ]
    },
    km2: {
      type: 'choice',
      stage: 2,
      title: '知識檢索 2/4：資料是單純的 FAQ 問答集嗎？',
      desc: '單純 FAQ 是已整理好的「問題／答案」配對；規章、手冊、公文或多篇文件屬於非單純 FAQ。',
      options: [
        { id: 'y', label: '是，文件來源只有標準化FAQ', set: { kmContentType: 'FAQ' }, next: 'km3' },
        { id: 'n', label: '否，文件來源包含規章、手冊或其他文件等等', set: { kmContentType: '非 FAQ 文件' }, next: 'km_sources' }
      ]
    },
    km3: {
      type: 'choice',
      stage: 2,
      title: '知識檢索 3/4：這份 FAQ 是全行公開文件嗎？',
      desc: '公開文件指行內所有同仁都可以查閱與使用，不受處部、角色或個別權限限制。',
      options: [
        {
          id: 'public', label: '是，行內所有同仁都可使用（通用型）',
          set: { kmType: '公開 FAQ（富幫手）', fastTrack: 'faq', route: '請洽資訊總部 IT 詢問富幫手使用方式' }, next: 'out_faq'
        },
        {
          id: 'restricted', label: '否，只限特定處部、角色或人員使用（專用型）',
          set: { kmType: '限制型 FAQ（KM1.0/KM2.0專用型）', fastTrack: 'km2', kmSourcePrivate: '是', route: '下載 KM1.0/KM2.0專用型需求評估表並向智金處提案' }, next: 'km_benefit'
        }
      ]
    },
    km_sources: {
      type: 'multi_choice',
      stage: 2,
      title: '知識檢索 4/4：請選擇所有會用到的資料來源',
      desc: '可複選。若包含僅處部內部可查閱的資料，後續將先填妥資料明細，再產出 KM1.0/KM2.0專用型需求評估表。',
      nextLabel: '完成判斷 →',
      options: [
        { id: 'bank_docs', icon: '', label: '銀行文件庫', desc: '全行共用或已由銀行統一管理的文件庫', set: { kmSourceBank: '是', route: '下載 KM1.0/KM2.0通用型需求評估表並向智金處提案' } },
        { id: 'eip_docs', icon: '', label: 'EIP 文件庫', desc: '行內 EIP 已公開且一般同仁可查閱的文件', set: { kmSourceEip: '是', route: '下載 KM1.0/KM2.0通用型需求評估表並向智金處提案' } },
        { id: 'dept_private', icon: '', label: '處部內部資料', desc: '僅特定處部、角色或被授權人員才能查閱的資料', set: { kmSourcePrivate: '是', route: '下載 KM1.0/KM2.0專用型需求評估表並向智金處提案' } },
        { id: 'external_web', icon: '', label: '外部網站', desc: '行外網站或特定網頁資源（如理財學院等），須填寫網址並評估網頁擷取可行性' },
        { id: 'other', icon: '', label: '其他資料來源', desc: '請在下方填寫資料來源名稱；若僅限處部查閱，請同時勾選「處部內部資料」' }
      ],
      routes: [
        { includes: 'dept_private', next: 'km_benefit' },
        { default: true, next: 'km_benefit' }
      ]
    },
    km_benefit: {
      type: 'km_benefit',
      stage: 2,
      pageId: 'P3-KM2',
      title: '檢索文件與效益試算（KM2.0）',
      desc: '填文件大類與大約份數即可，免逐一列檔名。',
      nextLabel: '下一步：專案名稱與聯絡窗口 →'
    },

    /* ---- OCR 快速驗測檢核（Fast-Track） ---- */
    ocr: {
      type: 'ocr',
      stage: 2,
      title: '文件辨識（OCR）快速評估',
      desc: '',
      next: 'ocr_verify'
    },
    ocr_verify: {
      type: 'ocr_verify',
      stage: 2,
      title: 'OCR 驗測所需欄位與範例示意',
      desc: '',
      next: 'start'
    },

    /* ---------------- Step 4-A 現行流程 (As-Is) ➔ 改善後 (To-Be) 需求填寫 ---------------- */
    wwwww: {
      type: 'wwwww',
      stage: 2,
      title: '作業流程與效益說明（一般需求申請表）',
      desc: '',
      next: 'start',
      nextLabel: '下一步：專案名稱與聯絡窗口 →',
      sections: [
        {
          key: 'who', label: '人', title: '需求使用者與工作職掌',
          multiUser: true
        },
        {
          key: 'what', label: '事', title: '現行工作流程與作業痛點',
          fields: [
            { key: 'flow', label: '現行工作流程（依序拆解步驟）', type: 'textarea', minLen: 10, placeholder: '例：1. 【接收文件】（放款經辦）：手動下載整理文件 -> 2. 【審查內容】（審查人員）：逐份比對欄位' },
            { key: 'pain', label: '現行作業痛點（哪一步驟遇到困難？）', type: 'textarea', minLen: 10, placeholder: '例：紙本謄本欄位多達35個且中英數字混雜，人工對照登打極為耗時且容易疲累出錯，覆核需花費倍增時間重新核對' },
            { key: 'aiPoint', label: '希望 AI 介入改善的環節', type: 'textarea', minLen: 10, placeholder: '例：透過 AI 自動抽取謄本欄位並標準化產出 Excel，取代人工手動登打，人工僅需在最後環節快速確認' }
          ]
        },
        {
          key: 'when', label: '時', title: '發生情境與頻率',
          fields: []
        },
        {
          key: 'where', label: '地', title: '使用系統 / 通路 / 資料源',
          fields: [
            { key: 'channel', label: '使用入口或通路？需系統開發或串接嗎？', type: 'textarea', minLen: 6, placeholder: '例：於內部 Web 平台使用；產出資料需轉入 AS400 核心系統' }
          ]
        },
        {
          key: 'thing', label: '物', title: '預期產出內容',
          fields: [
            { key: 'output', label: '預期 AI 產出格式與內容', type: 'textarea', minLen: 6, placeholder: '例：自動產出包含35個標準欄位之 AS400 可讀取 Excel 文件' }
          ]
        }
      ]
    },

    /* ---------------- Step 4-B 系統與個資檢核 ---------------- */
    meta_info: {
      type: 'form',
      stage: 2,
      title: '系統與個資檢核',
      desc: '',
      next: 'out_propose',
      nextLabel: '下一步：專案名稱與聯絡窗口 →',
      fields: [
        {
          key: 'hasSys', label: '需要架設或串接現有系統嗎？', type: 'radio', required: true,
          options: ['不需要', '架設或串接現有系統', '不確定，請協助評估']
        },
        {
          key: 'hasPII', label: '處理資料包含個人資料嗎？', type: 'radio', required: true,
          options: ['無個資', '有個資', '不確定，請協助評估'],
          help: '僅填資料種類（如姓名、帳號），切勿輸入真實客戶個資。'
        },
        {
          key: 'hasBudget', label: '已有規劃預算嗎？', type: 'radio', required: false,
          options: ['有預算', '無預算', '不確定，待評估']
        }
      ]
    },

    /* ================= 結果與產出 ================= */
    /* 快速軌道結果 1：OCR 專用驗測規格單 */
    out_ocr_fast: {
      type: 'outcome', kind: 'FAST_OCR', title: '文件辨識 (OCR) 快速驗測申請',
      unit: '智能金融處 智能應用科',
      summary: '核准可行者可直接導入，免辦 PoC。'
    },

    /* 快速軌道結果 2：非 AI / 轉介資訊總部 IT (RPA/系統) */
    out_it_rpa: {
      type: 'outcome', kind: 'FAST_REFER', title: '非 AI 需求：轉介資訊總部（IT RPA）',
      unit: '資訊總部（IT）',
      summary: '此需求屬於「流程自動化（RPA / Rule Base）」：資料來源、格式及作業流程固定，可透過明確規則判斷執行邏輯。',
      tools: ['Power Automate', 'UiPath'],
      steps: ['這類需求由資訊總部受理，請直接聯繫窗口討論排程，不用向智金處提案']
    },
    out_ds_bi: {
      type: 'outcome', kind: 'FAST_REFER', title: '非 AI 需求：轉介數據科學處（BI 視覺化）',
      unit: '數據科學處',
      summary: '需求主要是統計分析、報表產製、儀表板展示或指標追蹤，屬數據分析與視覺化。',
      tools: ['Power BI', 'Tableau'],
      steps: ['這類需求由數據科學處受理，請直接聯繫窗口討論，不用向智金處提案']
    },

    /* 快速軌道結果 4：特定專責通道（智能外撥） */
    out_call: {
      type: 'outcome', kind: 'FAST_GUIDE', title: '智能外撥：轉作服總部專責申請',
      unit: '作服總部 作業智能規劃科',
      summary: '智能外撥有專屬申請流程，由作服總部作業智能規劃科統一受理，本網站不提供申請表。',
      steps: [
        '填寫業務自評（表A），檢核項目 1、2 須皆為「是」',
        '填寫外撥申請單（表B），經申請單位科級主管核准，統一送作服總部作業智能規劃科評估',
        '經部級主管、法遵主管簽核後進行測試與上線'
      ]
    },

    /* 快速軌道結果：富幫手轉介 IT；知識檢索需求評估另走提案路徑 */
    out_faq: {
      type: 'outcome', kind: 'FAST_GUIDE', title: '公開 FAQ（富幫手）：請洽資訊總部 IT',
      unit: '資訊總部 IT',
      summary: '全行公開的標準化 FAQ 請直接洽資訊總部 IT 申請富幫手，不用向智能金融處提案。',
      steps: [
        '整理預計提供的標準化 FAQ 問答資料',
        '洽資訊總部 IT 確認富幫手的申請、建置及驗測方式',
        '依資訊總部 IT 提供的流程辦理'
      ]
    },
    out_km_interview: {
      type: 'outcome', kind: 'KM_EVALUATION', title: 'KM2.0 需求評估表（下載後送智金處）',
      unit: '智能金融處 智能應用科',
      summary: '含處部內部資料，下載確認後即可送智金處評估。',
      steps: [
        '下載 KM2.0 需求評估表並核對內容',
        '完成單位內部確認',
        '經處部 AI 主責單位提交智金處評估'
      ]
    },
    out_km2g: {
      type: 'outcome', kind: 'KM_EVALUATION', title: 'KM2.0 需求評估表（下載後送智金處）',
      unit: '智能金融處 智能應用科',
      summary: '不含處部內部資料，下載確認後即可送智金處評估。',
      steps: [
        '下載 KM2.0 需求評估表並核對內容',
        '完成單位內部確認',
        '經處部 AI 主責單位提交智金處評估'
      ]
    },
    out_contact: {
      type: 'outcome', kind: 'CONTACT', title: '需要進一步討論',
      unit: '處部 AI 主責單位 → 智能應用科窗口',
      summary: '目前資訊還不足以直接分流，建議先找處部 AI 主責單位一起討論，再視需要聯繫智能應用科窗口。',
      steps: ['將本評估單提供給處部 AI 主責單位討論']
    },
    out_contact_ai: {
      type: 'outcome', kind: 'CONTACT', title: '請與智金處窗口聯繫',
      unit: '智能金融處 智能應用科',
      summary: '這項需求適合用 AI，但無法直接對應現有八大場景，請聯繫智能應用科對接窗口一起釐清。',
      steps: ['將本評估單提供給智能應用科對接窗口進行會談']
    },
    out_not_ocr: {
      type: 'outcome', kind: 'CONTACT', title: '非文件辨識，請重新選場景或改填一般需求申請表',
      unit: '—',
      summary: '這項需求不屬於單純 OCR 文件辨識。您可以重選其他 AI 場景，或直接改填一般需求申請表由智金處評估。'
    },
    out_ocr_improve: {
      type: 'outcome', kind: 'IMPROVE', title: '建議改善文件品質，或改填一般需求申請表',
      unit: '需求單位 / 智能金融處',
      summary: '本案文件多為大量手寫或掃描模糊，暫不符合 OCR 快速驗測條件。建議提升清晰度後再測，或直接改填一般需求申請表送審。',
      steps: [
        '改善文件格式、減少手寫、提升解析度至 300dpi 以上後再行送測',
        '或改填一般需求申請表，補充流程與需求後送審'
      ]
    },
    out_unclear: {
      type: 'outcome', kind: 'IMPROVE', title: '需求尚不明確',
      unit: '處部 AI 主責單位',
      summary: '「人、事、時、地、物」還有部分缺漏，建議補齊後再產出提案簡報。',
      steps: ['參考下方缺漏項目補充說明，補齊後隨時回來產出一般需求申請表']
    },

    /* 一般需求申請表結果 */
    out_propose: {
      type: 'outcome', kind: 'FULL_PROPOSAL', title: '已整理完成！請下載一般需求申請表',
      unit: '智能金融處（經處部 AI 主責單位提交）',
      summary: '下載簡報並完成單位簽核後，即可送交智金處評估。',
      steps: [
        '下載 PPT 簡報並核對填寫內容',
        '完成單位簽核（經辦 → 科主管 → 主責主管 → 單位主管）',
        '送交智能金融處窗口評估（約 2–3 週）'
      ]
    }
  },

  /* 提案流程（移除 PMO，僅保留 PM / TPM 角色） */
  proposalSteps: [
    { side: '需求單位', title: '內部彙整 AI 需求', who: 'AI 主責單位主管', desc: '彙整、排序總處部內 AI 需求' },
    { side: '需求單位', title: '填寫並簽核一般需求申請表', who: '經辦 → 科主管 → 主責主管 → 單位主管', desc: '完成第一階段需求簽核' },
    { side: '需求單位', title: '提交智金處', who: 'AI 主責單位主管', desc: '提交給智金處各總處對接窗口（由智金處 PM/TPM 受理編號）' },
    { side: '智金處', title: '智金評估與簽核', who: '經辦 → 業務評估 → 技術評估 → 綜合評估 → 主管', desc: '完成技術與效益評估簽核', time: '約 2–3 週' },
    { side: '智金處', title: '智金送回需求單位', who: '智金各總處窗口 (PM/TPM)', desc: '將評估簽核版申請表回覆給需求單位' },
    { side: '需求單位', title: '確認與再次簽核', who: '經辦 → 科主管 → 主責主管 → 單位主管', desc: '第二階段確認智金評估結果', time: '約 2–3 週' },
    { side: '智金處', title: 'Pipeline 呈報', who: '智金處', desc: '向副董呈報專案進展' },
    { side: '雙方', title: '後續推進', who: '需求單位、智金處 (PM/TPM)', desc: '核可後啟動 PoC 或正式導入' }
  ],

  /* 常見問題 */
  faq: [
    ['AI 功能越來越強大，什麼都能讓 AI 做？', '導入 AI 前須評估成本、使用頻率、資料品質、答案正確性及預期效益。若只是固定規則或低頻率作業，既有系統或人工流程可能已足夠；若需要大量閱讀、判斷或生成內容，AI 才較能發揮價值。'],
    ['ChatGPT 這麼好用，行內導入的工具也是嗎？', '公開版 ChatGPT 回答未必一致，也不懂銀行內規與 know-how；行內工具須符合資安、個資及法遵要求，並結合內部資料，才能穩定支援業務。'],
    ['智金處負責 AI 服務的哪些範圍？', '以生成式 AI 為主，如知識檢索、報告生成、客服與 Agent；文件辨識等非生成式 AI 也會視業務需求納入評估。前端介面設計、系統程式介接須請業管 IT 負責。若需 PoC，智金處協助驗測規劃；副董核可上線導入後，由提案單位 PM 與業管系統 IT 主導後續上線。'],
    ['智金處會協助檢視 As-Is / To-Be（現況與期望流程）嗎？', '會的，我們可以一起討論並協助釐清現行作法（As-Is）與期望流程（To-Be）；不過申請表內容還是需要由需求單位確認填寫喔。'],
    ['想法很初步，不確定能不能落實，該找誰討論？', '建議先找各處部 AI 主責單位初步聊聊；若需要智金處協助，再聯繫智能應用科負責該處部的窗口。'],
    ['AI 專案導入需要多久？', '先完成需求訪談與內部核定，再進入 PoC（小規模概念驗證）或正式導入。PoC 約 2 至 3 個月；若涉及系統介接與驗測，正式導入通常需 3 至 6 個月以上。']
  ],

  /* 頁面代號對照表（每頁唯一編號，方便團隊溝通） */
  pageIdMap: {
    triage: 'P1-1',
    unsure1: 'P1-2',
    unsure2: 'P1-3',
    unsure3: 'P1-4',
    unsure4: 'P1-5',
    scenario: 'P2-1',
    km1: 'P3-KM1',
    km1_legacy: 'P3-KM1L',
    km2: 'P3-KM1b',
    km3: 'P3-KM1c',
    km_sources: 'P3-KM1d',
    km_benefit: 'P3-KM2',
    ocr: 'P3-OCR',
    ocr_verify: 'P3-OCR-2',
    wwwww: 'P3-R1',
    meta_info: 'P3-R2',
    start: 'P4-1',
    out_propose: 'P5-O1',
    out_ocr_fast: 'P5-O2',
    out_ocr_improve: 'P5-O3',
    out_not_ocr: 'P5-O4',
    out_unclear: 'P5-O5',
    out_it_rpa: 'P5-O6',
    out_ds_bi: 'P5-O8',
    out_call: 'P5-O12',
    out_faq: 'P5-O14',
    out_km2g: 'P5-O15',
    out_km_interview: 'P5-O16',
    out_contact: 'P5-O17',
    out_contact_ai: 'P5-O18'
  }
};

// 將頁面代號綁定至各個 node 物件
Object.entries(window.FLOW.pageIdMap).forEach(([key, pageId]) => {
  if (window.FLOW.nodes[key]) window.FLOW.nodes[key].pageId = pageId;
});
