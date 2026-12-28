/*
 * FAPGT 營運工具邏輯(100% 純本機離線運算，免後端)
 * 1. 離線提案彙整總表(支援 .json 與送案完整包 .zip)
 * 2. 既有專案名單更新產生器(existing_projects.js)
 * 3. 系統設定健康檢查與窗口信箱片段產生器
 */
(function () {
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
  const F = window.FLOW || {};
  const N = F.nodes || {};
  const FTE_BASE = F.meta?.fteBase || 1612.8;

  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  }[c]));

  let toastTimer = null;
  function toast(msg) {
    const el = $('#toast');
    if (!el) return;
    el.textContent = msg;
    el.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { el.hidden = true; }, 2600);
  }

  function fmtN(n, d = 0) {
    const num = Number(n);
    if (!Number.isFinite(num)) return '0';
    return num.toLocaleString('zh-TW', { minimumFractionDigits: d, maximumFractionDigits: d });
  }

  // 顯示版本號
  if ($('#adminVersionSub') && F.meta?.version) {
    $('#adminVersionSub').textContent = `${F.meta.org || '智能金融處'}｜目前網站版本：${F.meta.version}(僅供營運窗口本機使用)`;
  }

  // 分頁切換
  $$('.admin-tab').forEach(tab => {
    tab.addEventListener('click', () => {
      const target = tab.dataset.tab;
      $$('.admin-tab').forEach(t => {
        const on = t.dataset.tab === target;
        t.classList.toggle('is-active', on);
        t.setAttribute('aria-selected', on ? 'true' : 'false');
      });
      $$('.admin-panel').forEach(p => {
        p.hidden = p.id !== `tab-${target}`;
      });
    });
  });

  /* ================= Tab 1：離線提案彙整總表 ================= */
  const records = [];
  const errors = [];

  function fallbackComputeSummary(data) {
    const fm = data.form || {};
    const hist = Array.isArray(data.history) ? data.history : [];
    const curId = hist.length ? hist[hist.length - 1] : '';
    const node = N[curId] || {};
    const isOcr = Boolean(node.kind === 'FAST_OCR' || hist.includes('ocr'));
    const unit = [fm.division, fm.dept, fm.section].filter(Boolean).join(' / ');
    const contact = [fm.name, fm.ext].filter(Boolean).join(' ');

    // 簡易相容舊版無 _summary 的效益推算
    const periodMonthlyMul = { day: 21, week: 52 / 12, month: 1, quarter: 1 / 3, year: 1 / 12 };
    let monthlyHrs = 0;
    const isNoNewFte = isOcr && data.ocr?.isExpansion === '是' && data.ocr?.hasNewFte === '否';
    if (!isNoNewFte && Array.isArray(data.benefits)) {
      data.benefits.forEach(b => {
        const mode = b.calcMode || 'per_person';
        if (mode === 'overall') {
          const mul = periodMonthlyMul[b.overallPeriod || 'month'] || 1;
          const diff = (Number(b.currentHours) - Number(b.futureHours)) * mul;
          if (Number.isFinite(diff) && diff > 0) monthlyHrs += diff;
        } else if (mode === 'overall_pct') {
          const mul = periodMonthlyMul[b.overallPeriod || 'month'] || 1;
          const saved = Number(b.currentHours) * (Number(b.savingPct) / 100) * mul;
          if (Number.isFinite(saved) && saved > 0) monthlyHrs += saved;
        } else if (mode === 'total') {
          const mul = periodMonthlyMul[b.totalPeriod || 'month'] || 1;
          const diff = (Number(b.totalVolume) * mul * (Number(b.currentMinutes) - Number(b.futureMinutes))) / 60;
          if (Number.isFinite(diff) && diff > 0) monthlyHrs += diff;
        } else {
          const mul = periodMonthlyMul[b.frequencyUnit] || 0;
          if (mul > 0) {
            const diff = (Number(b.peopleCount) * Number(b.frequencyCount) * mul * (Number(b.currentMinutes) - Number(b.futureMinutes))) / 60;
            if (Number.isFinite(diff) && diff > 0) monthlyHrs += diff;
          }
        }
      });
    }
    const scRaw = data.choices?.scenario;
    const hasMentor = Array.isArray(scRaw) ? scRaw.includes('roleplay') : scRaw === 'roleplay';
    let mentorYearlyHours = 0;
    if (hasMentor && data.mentor) {
      const m = data.mentor;
      const a = Number(m.trainFreqYearly);
      const b = Number(m.trainPeoplePerPeriod);
      const c = Number(m.trainTimesPerPerson);
      const d = Number(m.trainAvgMinutes);
      if (Number.isFinite(a) && a >= 1 && a <= 10000 &&
          Number.isFinite(b) && b >= 1 && b <= 100000 &&
          Number.isFinite(c) && c >= 1 && c <= 10000 &&
          Number.isFinite(d) && d >= 0.1 && d <= 1440) {
        mentorYearlyHours = (a * b * c * d) / 60;
      }
    }
    const yearlyHours = Math.round((monthlyHrs * 12 + mentorYearlyHours) * 10) / 10;
    const fte = Math.round((yearlyHours / FTE_BASE) * 100) / 100;
    const unitCost = Number(isOcr ? (data.ocr?.ocrAnnualFteCost || fm.annualFteCost) : fm.annualFteCost) || 0;
    const annualSavingAmt = (unitCost > 0 && fte > 0) ? Math.round(fte * unitCost) : 0;

    let ocrQualifiedCount = 0;
    let ocrMonthlyCost = 0;
    if (isOcr) {
      const docs = data.ocr?.isExpansion === '是' ? (data.ocr?.newDocuments || []) : (data.ocr?.docs || []);
      docs.forEach(d => {
        if (d && d.isOcr === '是' && (d.printed === '是' || d.printed === '少量手寫') && d.clear === '是') {
          ocrQualifiedCount++;
          const v = Number(d.volume) || 0;
          const p = Number(d.avgPages) || 0;
          const r = Number(d.unitCostPerPage) || 0;
          if (v > 0 && p > 0 && r > 0) ocrMonthlyCost += v * p * r;
        }
      });
    }

    let scenario = '';
    const sc = data.choices?.scenario;
    if (Array.isArray(sc) && sc.length) {
      const opts = N.scenario?.options || [];
      scenario = sc.map(k => opts.find(o => o.id === k)?.set?.scenario || k).join(' ＋ ');
    } else if (isOcr) {
      scenario = 'OCR 文件辨識';
    } else if (hist.includes('km1') || hist.includes('km_benefit')) {
      scenario = '知識檢索';
    } else {
      scenario = '一般 AI 需求';
    }

    return {
      projectName: fm.projectName || '',
      division: fm.division || '',
      dept: fm.dept || '',
      section: fm.section || '',
      unit,
      contactName: fm.name || '',
      contactExt: fm.ext || '',
      contact,
      scenario,
      outcomeId: curId,
      outcomeTitle: node.title || (curId ? curId : '填寫中(尚未抵達結果頁)'),
      route: fm.route || '',
      yearlyHours,
      fte,
      annualSavingAmt,
      isOcr,
      ocrIsExpansion: isOcr ? (data.ocr?.isExpansion || '否') : '',
      ocrQualifiedCount,
      ocrMonthlyCost: Math.round(ocrMonthlyCost),
      ocrYearlyCost: Math.round(ocrMonthlyCost * 12),
      ocrApiCost: isOcr ? (data.ocr?.apiCostStatus === 'amount' && data.ocr?.apiCostAmount ? `$${fmtN(data.ocr.apiCostAmount)}` : '待評估') : '',
      updatedAt: data.updatedAt || ''
    };
  }

  function parseJsonText(text, sourceName) {
    let data;
    try {
      data = JSON.parse(text);
    } catch (_e) {
      errors.push({ file: sourceName, reason: 'JSON 格式損毀，無法解析' });
      return;
    }
    if (!data || typeof data !== 'object' || !Array.isArray(data.history)) {
      errors.push({ file: sourceName, reason: '非本系統匯出之提案草稿(缺少 history 結構)' });
      return;
    }
    const sum = (data._summary && typeof data._summary === 'object' && data._summary.projectName !== undefined)
      ? data._summary
      : fallbackComputeSummary(data);

    records.push({
      id: `${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
      sourceFile: sourceName,
      ...sum
    });
  }

  async function ingestFiles(fileList) {
    const files = Array.from(fileList || []);
    if (!files.length) return;
    let addedBefore = records.length;
    let errBefore = errors.length;

    const MAX_ADMIN_FILE_BYTES = 25 * 1024 * 1024; // 單檔上限 25 MB，防止異常超大檔造成瀏覽器卡頓
    for (const file of files) {
      const name = file.name || '未命名檔案';
      if (file.size === 0) {
        errors.push({ file: name, reason: '檔案為空白(0 Byte)' });
        continue;
      }
      if (file.size > MAX_ADMIN_FILE_BYTES) {
        errors.push({ file: name, reason: '檔案超過 25 MB 上限，已略過以保護瀏覽器穩定' });
        continue;
      }
      if (/\.json$/i.test(name)) {
        const txt = await file.text();
        parseJsonText(txt, name);
      } else if (/\.zip$/i.test(name)) {
        if (typeof window.JSZip !== 'function') {
          errors.push({ file: name, reason: '缺少解壓元件 JSZip' });
          continue;
        }
        try {
          const buf = await file.arrayBuffer();
          const zip = await JSZip.loadAsync(buf);
          const jsonEntries = Object.values(zip.files).filter(f => !f.dir && /\.json$/i.test(f.name));
          if (!jsonEntries.length) {
            errors.push({ file: name, reason: '壓縮檔內找不到 .json 提案草稿檔' });
            continue;
          }
          for (const entry of jsonEntries) {
            const txt = await entry.async('string');
            parseJsonText(txt, `${name} ➔ ${entry.name}`);
          }
        } catch (_e) {
          errors.push({ file: name, reason: '無法開啟 .zip 壓縮檔(可能已損毀)' });
        }
      } else {
        errors.push({ file: name, reason: '不支援的副檔名(僅接受 .json 或 .zip 送案包)' });
      }
    }

    renderConsolidation();
    const added = records.length - addedBefore;
    const newErrs = errors.length - errBefore;
    toast(`已匯入 ${added} 筆有效提案${newErrs ? `(另有 ${newErrs} 筆異常已略過)` : ''}`);
  }

  function renderConsolidation() {
    const kpisEl = $('#adminKpis');
    const actionsEl = $('#adminConsolidateActions');
    const errEl = $('#adminErrorList');
    const wrapEl = $('#adminTableWrap');
    const tbody = $('#adminTableBody');
    const dupHint = $('#adminDupHint');

    // 偵測重複專案名稱
    const nameCounts = {};
    records.forEach(r => {
      const key = (r.projectName || '').trim();
      if (key) nameCounts[key] = (nameCounts[key] || 0) + 1;
    });
    const dupNames = Object.keys(nameCounts).filter(k => nameCounts[k] > 1);

    if (errors.length) {
      errEl.innerHTML = `<div class="notice warn"><strong>以下 ${errors.length} 個檔案未能匯入(已自動略過)：</strong><ul style="margin:6px 0 0;padding-left:20px">${errors.map(e => `<li><b>${esc(e.file)}</b>：${esc(e.reason)}</li>`).join('')}</ul></div>`;
    } else {
      errEl.innerHTML = '';
    }

    if (!records.length) {
      kpisEl.hidden = true;
      actionsEl.hidden = true;
      wrapEl.hidden = true;
      return;
    }

    const totalFte = records.reduce((s, r) => s + (Number(r.fte) || 0), 0);
    const totalHours = records.reduce((s, r) => s + (Number(r.yearlyHours) || 0), 0);
    const totalSaving = records.reduce((s, r) => s + (Number(r.annualSavingAmt) || 0), 0);
    const ocrCount = records.filter(r => r.isOcr).length;
    const totalOcrMonth = records.reduce((s, r) => s + (Number(r.ocrMonthlyCost) || 0), 0);

    kpisEl.hidden = false;
    kpisEl.innerHTML = `
      <div class="kpi-card"><div class="kpi-label">有效彙整提案</div><div class="kpi-val">${records.length} 件</div></div>
      <div class="kpi-card"><div class="kpi-label">合計年節省工時</div><div class="kpi-val">${fmtN(totalHours, 1)} h</div></div>
      <div class="kpi-card"><div class="kpi-label">合計預估效益</div><div class="kpi-val">${fmtN(totalFte, 2)} FTE</div></div>
      <div class="kpi-card"><div class="kpi-label">預估年省成本</div><div class="kpi-val">$${fmtN(totalSaving, 0)}</div></div>
      <div class="kpi-card"><div class="kpi-label">OCR 案件／月辨識費</div><div class="kpi-val">${ocrCount} 件｜$${fmtN(totalOcrMonth, 0)}</div></div>
    `;

    actionsEl.hidden = false;
    dupHint.textContent = dupNames.length ? `⚠ 偵測到重複案名：${dupNames.join('、')}(請確認是否重複匯入)` : '';
    wrapEl.hidden = false;

    tbody.innerHTML = records.map((r, i) => {
      const pName = (r.projectName || '').trim();
      const isDup = pName && nameCounts[pName] > 1;
      const statusHtml = isDup
        ? '<span class="status-chip warn">重複案名</span>'
        : (!pName ? '<span class="status-chip warn">未填案名</span>' : '<span class="status-chip ok">正常</span>');
      return `<tr>
        <td>${i + 1}</td>
        <td style="font-size:12px;color:#787671">${esc(r.sourceFile)}</td>
        <td><strong>${esc(pName || '(未命名)')}</strong></td>
        <td>${esc(r.unit || '—')}</td>
        <td>${esc(r.contact || '—')}</td>
        <td>${esc(r.scenario || '—')}</td>
        <td>${esc(r.outcomeTitle || '—')}</td>
        <td>${fmtN(r.yearlyHours, 1)}</td>
        <td>${fmtN(r.fte, 2)}</td>
        <td>${r.isOcr ? `${fmtN(r.ocrQualifiedCount || 0, 0)} 種／$${fmtN(r.ocrMonthlyCost || 0)}/月` : '—'}</td>
        <td>${statusHtml}</td>
        <td><button type="button" class="btn-icon" data-remove-rec="${esc(r.id)}" aria-label="移除第 ${i + 1} 筆提案" title="移除此筆提案">✕</button></td>
      </tr>`;
    }).join('');

    tbody.querySelectorAll('[data-remove-rec]').forEach(btn => {
      btn.addEventListener('click', () => {
        const idx = records.findIndex(x => x.id === btn.dataset.removeRec);
        if (idx >= 0) {
          records.splice(idx, 1);
          renderConsolidation();
        }
      });
    });
  }

  async function exportConsolidatedExcel() {
    if (!records.length) return toast('目前尚無有效提案可匯出');
    const detailHeaders = [
      '序號', '專案名稱', '所屬總處', '所屬處部', '科別', '聯絡窗口', '分機／電話',
      'AI 場景分類', '系統判斷結論', '建議辦理方式', '預估年省工時(h)', '預估節省 FTE',
      '預估年省金額(元)', '是否 OCR', 'OCR 擴充案', 'OCR 合格文件數', 'OCR 月辨識參考成本',
      'OCR API 串接費用', '最後更新時間', '來源檔案'
    ];
    const detailRows = records.map((r, i) => [
      i + 1, r.projectName || '未命名', r.division || '', r.dept || '', r.section || '',
      r.contactName || '', r.contactExt || '', r.scenario || '', r.outcomeTitle || '', r.route || '',
      Number(r.yearlyHours) || 0, Number(r.fte) || 0, Number(r.annualSavingAmt) || 0,
      r.isOcr ? '是' : '否', r.ocrIsExpansion || '', Number(r.ocrQualifiedCount) || 0,
      Number(r.ocrMonthlyCost) || 0, r.ocrApiCost || '', r.updatedAt || '', r.sourceFile || ''
    ]);

    // 依處部與場景做統計摘要
    const byDept = {};
    const byScenario = {};
    records.forEach(r => {
      const dk = r.dept || '未填處部';
      if (!byDept[dk]) byDept[dk] = { count: 0, fte: 0, hours: 0, saving: 0 };
      byDept[dk].count++;
      byDept[dk].fte += Number(r.fte) || 0;
      byDept[dk].hours += Number(r.yearlyHours) || 0;
      byDept[dk].saving += Number(r.annualSavingAmt) || 0;

      const sk = r.scenario || '一般 AI 需求';
      if (!byScenario[sk]) byScenario[sk] = { count: 0, fte: 0 };
      byScenario[sk].count++;
      byScenario[sk].fte += Number(r.fte) || 0;
    });

    const summaryRows = [
      ['【依提案處部統計】', '案件數', '合計年省工時(h)', '合計預估 FTE', '預估年省金額(元)'],
      ...Object.entries(byDept).map(([k, v]) => [k, v.count, Math.round(v.hours * 10) / 10, Math.round(v.fte * 100) / 100, Math.round(v.saving)]),
      ['', '', '', '', ''],
      ['【依 AI 場景統計】', '案件數', '合計預估 FTE', '', ''],
      ...Object.entries(byScenario).map(([k, v]) => [k, v.count, Math.round(v.fte * 100) / 100, '', ''])
    ];

    const blob = await window.FAPGT_XLSX.buildWorkbookBlob([
      {
        name: '全行AI提案彙整總表',
        headers: detailHeaders,
        rows: detailRows,
        colWidths: [8, 24, 16, 16, 14, 12, 16, 20, 22, 24, 14, 12, 16, 10, 10, 14, 16, 16, 22, 28]
      },
      {
        name: '統計摘要',
        headers: ['統計維度', '數值 1', '數值 2', '數值 3', '數值 4'],
        rows: summaryRows,
        colWidths: [26, 14, 18, 16, 18]
      }
    ], { title: '全行 AI 提案統計總表' });

    const d = new Date();
    const stamp = `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}`;
    window.FAPGT_XLSX.downloadBlob(blob, `全行AI提案統計總表_${stamp}.xlsx`);
    toast(`已匯出 ${records.length} 筆提案至 Excel 總表！`);
  }

  const dz = $('#adminDropzone');
  const fi = $('#adminFileInput');
  dz?.addEventListener('click', () => fi?.click());
  dz?.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); fi?.click(); } });
  dz?.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('is-dragover'); });
  dz?.addEventListener('dragleave', () => dz.classList.remove('is-dragover'));
  dz?.addEventListener('drop', e => {
    e.preventDefault();
    dz.classList.remove('is-dragover');
    ingestFiles(e.dataTransfer?.files);
  });
  fi?.addEventListener('change', e => {
    ingestFiles(e.target.files);
    e.target.value = '';
  });
  $('#btnExportConsolidatedXlsx')?.addEventListener('click', exportConsolidatedExcel);
  $('#btnClearConsolidated')?.addEventListener('click', () => {
    if (!confirm('確定要清除全部已彙整的案件清單嗎？此動作無法復原。')) return;
    records.length = 0;
    errors.length = 0;
    renderConsolidation();
    toast('已清除彙整清單');
  });

  /* ================= Tab 2：既有專案名單更新產生器 ================= */
  let generatedProjectsJs = '';

  function loadCurrentProjectsToInput() {
    const list = Array.isArray(window.EXISTING_PROJECTS) ? window.EXISTING_PROJECTS : [];
    $('#projectsRawInput').value = list.map(it => [it.name, it.dept, it.year].filter(Boolean).join('｜')).join('\n');
    toast(`已載入目前系統中的 ${list.length} 筆既有專案`);
  }

  function generateProjectsJsFile() {
    const raw = ($('#projectsRawInput').value || '').trim();
    if (!raw) return toast('請先貼上至少一筆專案名稱');
    const seen = new Set();
    const cleaned = [];
    raw.split(/\r?\n/).forEach(line => {
      const trimmed = line.trim();
      if (!trimmed || trimmed.startsWith('#') || trimmed.startsWith('//')) return;
      const parts = trimmed.includes('\t')
        ? trimmed.split('\t').map(s => s.trim())
        : trimmed.split(/[｜|]/).map(s => s.trim());
      const sanitizeTpl = (s) => String(s || '').replace(/\\/g, '\\\\').replace(/`/g, '').replace(/\$\{/g, '\\${');
      const name = sanitizeTpl(parts[0]);
      if (!name) return;
      const key = name.replace(/\s+/g, '').toLowerCase();
      if (seen.has(key)) return;
      seen.add(key);
      const dept = sanitizeTpl(parts[1]);
      const year = sanitizeTpl(parts[2]);
      cleaned.push([name, dept, year].filter(Boolean).join('｜'));
    });

    if (!cleaned.length) return toast('找不到有效的專案名稱列');
    const today = new Date().toISOString().slice(0, 10);
    generatedProjectsJs = `/*
 * 既有 AI 專案名稱名單(供 P4-1 專案名稱重複／相似檢查使用)
 * 最後更新日期：${today}(由營運工具 admin.html 產生，共 ${cleaned.length} 筆)
 */
(function () {
  const EXISTING_PROJECTS_RAW = \`
${cleaned.join('\n')}
  \`;

  window.EXISTING_PROJECTS = EXISTING_PROJECTS_RAW
    .split(/\\r?\\n/)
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
`;
    $('#projectsJsOutput').value = generatedProjectsJs;
    $('#projectsCountPreview').textContent = `已整理去重：共 ${cleaned.length} 筆有效專案`;
    $('#btnDownloadProjectsJs').disabled = false;
    $('#btnCopyProjectsJs').disabled = false;
    toast(`已產生 ${cleaned.length} 筆名單的新版 existing_projects.js`);
  }

  $('#btnLoadCurrentProjects')?.addEventListener('click', loadCurrentProjectsToInput);
  $('#btnGenerateProjectsJs')?.addEventListener('click', generateProjectsJsFile);
  $('#btnDownloadProjectsJs')?.addEventListener('click', () => {
    if (!generatedProjectsJs) return;
    const blob = new Blob([generatedProjectsJs], { type: 'application/javascript;charset=utf-8' });
    window.FAPGT_XLSX.downloadBlob(blob, 'existing_projects.js');
    toast('已下載新版 existing_projects.js(覆蓋至 js/ 資料夾即可生效)');
  });
  $('#btnCopyProjectsJs')?.addEventListener('click', async () => {
    if (!generatedProjectsJs) return;
    try {
      await navigator.clipboard.writeText(generatedProjectsJs);
      toast('已複製 existing_projects.js 完整內容');
    } catch (_e) {
      $('#projectsJsOutput').select();
      document.execCommand('copy');
      toast('已複製 existing_projects.js 完整內容');
    }
  });

  /* ================= Tab 3：系統設定健康檢查與窗口信箱產生器 ================= */
  const CONTACT_LABELS = {
    aiIntake: '智能金融處提案收件窗口',
    predModel: '數據預測與評分模型窗口',
    itRpa: '資訊總部 IT / RPA 窗口',
    dsBi: '數據科學處 BI 報表窗口',
    copilotOwner: 'Copilot 自主開發備查窗口',
    feedbackOwner: '網站卡關與問題回報窗口'
  };

  function renderHealthCheck() {
    const contacts = F.contacts || {};
    const integrations = F.integrations || {};
    const projCount = Array.isArray(window.EXISTING_PROJECTS) ? window.EXISTING_PROJECTS.length : 0;
    const filledContacts = Object.keys(CONTACT_LABELS).filter(k => String(contacts[k] || '').trim()).length;
    const totalContacts = Object.keys(CONTACT_LABELS).length;
    const activeIntegrations = Object.values(integrations).filter(v => String(v || '').trim()).length;

    $('#healthReport').innerHTML = `
      <div class="kpi-grid">
        <div class="kpi-card"><div class="kpi-label">既有專案防重名單</div><div class="kpi-val">${projCount} 筆</div></div>
        <div class="kpi-card"><div class="kpi-label">已設定窗口信箱</div><div class="kpi-val">${filledContacts} / ${totalContacts}</div></div>
        <div class="kpi-card"><div class="kpi-label">內網 Webhook 接口</div><div class="kpi-val">${activeIntegrations} / 5 啟用</div></div>
      </div>
      <div class="admin-table-wrap">
        <table class="admin-table">
          <thead><tr><th>檢查項目</th><th>目前設定值</th><th>狀態與建議</th></tr></thead>
          <tbody>
            <tr>
              <td>流程圖分支開關</td>
              <td>${F.features?.enableWorkflowBranch !== false ? '開啟(最多 ' + (F.features?.maxBranchPaths || 3) + ' 條分支)' : '關閉(單線模式)'}</td>
              <td><span class="status-chip ok">正常</span></td>
            </tr>
            <tr>
              <td>窗口聯絡信箱設定</td>
              <td>已設定 ${filledContacts} / ${totalContacts} 組(請於下方表單直接檢視與編輯)</td>
              <td>${filledContacts === totalContacts ? '<span class="status-chip ok">已全部設定</span>' : '<span class="status-chip warn">尚有 ' + (totalContacts - filledContacts) + ' 組留空(留空時 Outlook 收件人為空白)</span>'}</td>
            </tr>
          </tbody>
        </table>
      </div>
    `;

    const grid = $('#contactEditorGrid');
    grid.innerHTML = Object.entries(CONTACT_LABELS).map(([k, label]) => `
      <div class="contact-field">
        <label for="ce_${k}">${esc(label)} <span class="badge-opt">選填，留空沿用預設</span></label>
        <input type="email" id="ce_${k}" data-ck="${k}" value="${esc(contacts[k] || '')}" placeholder="例：name@fubon.com">
      </div>
    `).join('');

    function updateSnippet() {
      const lines = Object.keys(CONTACT_LABELS).map((k, idx, arr) => {
        const v = ($(`#ce_${k}`)?.value || '').trim().replace(/\\/g, '\\\\').replace(/'/g, "\\'").replace(/[\r\n]+/g, '');
        const comma = idx < arr.length - 1 ? ',' : '';
        return `    ${k}: '${v}'${comma}`;
      });
      $('#contactsSnippetOut').value = `  contacts: {\n${lines.join('\n')}\n  },`;
    }

    grid.querySelectorAll('input').forEach(inp => inp.addEventListener('input', updateSnippet));
    updateSnippet();

    $('#btnCopyContactsSnippet')?.addEventListener('click', async () => {
      const txt = $('#contactsSnippetOut').value;
      try {
        await navigator.clipboard.writeText(txt);
        toast('已複製 contacts 設定片段！貼回 js/config.js 即可');
      } catch (_e) {
        $('#contactsSnippetOut').select();
        document.execCommand('copy');
        toast('已複製 contacts 設定片段！');
      }
    });
  }

  renderHealthCheck();
  window.FAPGT_ADMIN = { ingestFiles, records, errors };
})();
