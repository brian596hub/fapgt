/*
 * 既有 AI 專案名稱名單（供 P4-1 專案名稱重複／相似檢查使用）
 * ============================================================
 * 【如何更新名單】
 * 1. 直接從 Excel 複製「專案名稱」整欄，貼到下方 EXISTING_PROJECTS_RAW 的反引號（`...`）之間，一行一筆即可。
 * 2. 可選格式：
 *    - 單純名稱：放款經辦 產權謄本文件辨識
 *    - 名稱｜單位｜年度：放款經辦 產權謄本文件辨識｜個金徵審處｜2025（用全形「｜」或半形「|」分隔，會一併顯示在提醒中）
 * 3. 儲存後重新整理網頁即可生效（若需重新打包單檔版 HTML，請執行 python3 tools/bundle/bundle.py）。
 * 4. 未來若接軌公司內網 SharePoint List／API，可改由 config.js 的 integrations.existingProjectsApiUrl 動態讀取。
 */
(function () {
  const EXISTING_PROJECTS_RAW = `
授信人員 徵審報告智能生成｜個金徵審處｜2025
放款經辦 產權謄本文件辨識｜作業服務總部｜2025
客服人員 智能知識檢索｜客戶服務處｜2025
法遵人員 法規異動智能檢核｜法令遵循處｜2025
理財經辦 理財報告智能生成｜財富管理處｜2025
信用卡作業 逾期照會智能外撥｜信用卡處｜2026
分行行員 臨櫃作業智能助理｜通路營運處｜2026
信託作業 契約條款文件辨識｜信託業務處｜2026
  `;

  window.EXISTING_PROJECTS = EXISTING_PROJECTS_RAW
    .split(/\r?\n/)
    .map(line => line.trim())
    .filter(line => line && !line.startsWith('#') && !line.startsWith('//'))
    .map(line => {
      const parts = line.split(/[｜|]/).map(s => s.trim());
      return {
        name: parts[0] || '',
        dept: parts[1] || '',
        year: parts[2] || ''
      };
    })
    .filter(item => item.name);
})();
