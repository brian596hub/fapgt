/*
 * 一鍵送案完整包 (.zip) ＋ 標準送案通知文稿(純本機離線打包，免後端)
 */
(function () {
  const CORE = window.FAPGT_CORE;
  if (!CORE) return;

  const NO_PPT_OUTCOMES = new Set([
    'out_call', 'out_faq', 'out_it_rpa', 'out_ds_bi',
    'out_contact', 'out_contact_ai',
    'out_not_ocr', 'out_ocr_improve', 'out_unclear'
  ]);

  function todayStamp() {
    const d = new Date();
    return `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}`;
  }

  function buildNoticeText(id, node) {
    const S = CORE.getState();
    const sum = CORE.computeExportSummary();
    const isOcr = node.kind === 'FAST_OCR';
    const lines = [
      `主旨：【AI 提案送件】${String(sum.projectName || '').trim() || '未命名專案'}(${sum.dept || '提案單位'})`,
      '',
      '您好，以下為本單位整理完成的 AI 需求提案摘要，完整簡報與草稿檔詳如附件：',
      '',
      `一、專案名稱：${String(sum.projectName || '').trim() || '未命名專案'}`,
      `二、提案單位：${sum.unit || '(未填)'}`,
      `三、聯絡窗口：${sum.contact || '(未填)'}`,
      `四、AI 場景分類：${sum.scenario || '一般 AI 專案需求'}`,
      `五、系統判斷結論：${node.title || ''}`,
      `六、建議辦理方式：${sum.route || '由智金處評估'}`,
      `七、預估效益摘要：${sum.benefitText || '(未估算時間數據)'}${sum.annualSavingAmt > 0 ? `(約省 $${CORE.fmtN(sum.annualSavingAmt, 0)} 元／年)` : ''}`
    ];

    if (isOcr) {
      lines.push(`八、OCR 辨識概況：合格文件 ${sum.ocrQualifiedCount} 種；預估月辨識成本約 $${CORE.fmtN(sum.ocrMonthlyCost, 0)} 元(年約 $${CORE.fmtN(sum.ocrYearlyCost, 0)} 元)；系統 API 串接費：${sum.ocrApiCost || '待評估'}`);
    }

    lines.push(
      '',
      '【附件檢核清單】',
      '1. 正式提案申請表簡報(.pptx，請依單位流程完成簽核)',
      '2. 專案可續編草稿檔(.json，供窗口後續彙整統計與接手調整)',
      '3. 一頁式主管摘要(.html，雙擊即可預覽或列印成 PDF)'
    );
    if (isOcr) {
      lines.push('4. OCR 待驗測文件與欄位清單(.xlsx，已依系統填寫內容預先整理)');
      lines.push('5. 各類文件代表性樣本(送件前每種至少先備妥 5 份、派案後寄給負責窗口，核准後補齊 30 份)');
    }
    lines.push('', `(本通知由 ${CORE.FLOW.meta.title} ${CORE.FLOW.meta.version} 產生)`);
    return lines.join('\n');
  }

  async function buildOcrChecklistXlsxBlob() {
    if (!window.FAPGT_XLSX) return null;
    const S = CORE.getState();
    const isExp = S.ocr?.isExpansion === '是';
    const docs = isExp
      ? (S.ocr.newDocuments || []).filter(CORE.docPass)
      : (S.ocr?.docs || []).filter(CORE.docPass);

    const docHeaders = ['順序', '文件名稱', '每月文件數量', '擷取欄位字體', '清晰度', '版面複雜度', '平均頁數', '參考單價/頁', '預計辨識秒數(秒/份)', '文件來源(A)', '進件傳送(A→B)', '文件儲存系統(B)', '登打資訊系統', '中繼暫存位置', 'OCR取得方式(B→C)', 'OCR輸出方式(C→D)', 'OCR結果儲存位置(D)'];
    const docRows = docs.map((d, i) => [
      i + 1, d.name || '', Number(d.volume) || d.volume || '', d.printed || '', d.clear || '',
      d.complexity || '', Number(d.avgPages) || '', Number(d.unitCostPerPage) || '',
      String(d.expectedSeconds ?? '').trim() !== '' && Number.isFinite(Number(d.expectedSeconds)) ? Number(d.expectedSeconds) : '',
      d.sourceA || '', d.transferAB2 || '', d.storageB2 || '', d.entrySystem || '',
      (d.hasTempStorage ? (d.tempStorage || '') : ''),
      d.transferB2C || '', d.transferCD || '', d.storageD || ''
    ]);

    const fieldHeaders = ['文件名稱', '欄位順序', '欲擷取欄位名稱', '機敏資料(含個資)', '遮蔽範例', '範例答案', '備註'];
    const fieldRows = [];
    const fieldSourceDocs = isExp
      ? [...(S.ocr?.previousDocuments || []), ...docs]
      : docs;
    fieldSourceDocs.forEach(d => {
      (d.targetFields || []).forEach((f, idx) => {
        if (!(f.name || '').trim()) return;
        fieldRows.push([d.name || '未命名文件', idx + 1, f.name, f.hasPii || '', f.maskedContent || '', f.exampleAnswer || '', f.notes || '']);
      });
    });

    return window.FAPGT_XLSX.buildWorkbookBlob([
      { name: 'OCR文件規格與串接', headers: docHeaders, rows: docRows, colWidths: [8, 22, 12, 14, 10, 12, 10, 12, 18, 18, 20, 22, 16, 16, 20] },
      { name: '欲擷取欄位清單', headers: fieldHeaders, rows: fieldRows, colWidths: [22, 10, 22, 16, 18, 22, 24] }
    ], { title: `${String(S.form?.projectName || '').trim() || 'OCR'} 驗測文件與欄位清單` });
  }

  async function downloadSubmissionBundle(id, node) {
    if (typeof window.JSZip !== 'function' && typeof window.FAPGT_LOAD_SCRIPT === 'function') {
      try { await window.FAPGT_LOAD_SCRIPT('js/jszip.min.js', false); } catch (_) {}
    }
    if (typeof window.JSZip !== 'function') {
      return CORE.toast('打包元件尚未載入，請重新整理後再試');
    }
    try {
      CORE.toast('正在打包送案完整包(.zip)，請稍候...');
      const pptRes = await CORE.generatePptxBlob({ silent: false });
      if (!pptRes) return;

      const draftPayload = await CORE.buildDraftExport(true);
      const bundleZip = new JSZip();
      const baseName = pptRes.cleanPName || 'AI專案提案';

      // 1. 正式簡報 PPTX
      bundleZip.file(pptRes.filename, pptRes.blob);
      // 2. 可續編草稿 JSON(含統計摘要與圖片)
      bundleZip.file(`${baseName}_專案草稿.json`, JSON.stringify(draftPayload, null, 2));
      // 3. 一頁式主管摘要 HTML
      if (window.FAPGT_QUALITY?.buildStandaloneSummaryHtml) {
        bundleZip.file(`${baseName}_一頁式主管摘要.html`, window.FAPGT_QUALITY.buildStandaloneSummaryHtml());
      }
      // 4. OCR 場景自動附帶預填好的 Excel 欄位清單
      if (node.kind === 'FAST_OCR') {
        const xlsxBlob = await buildOcrChecklistXlsxBlob();
        if (xlsxBlob) bundleZip.file(`${baseName}_OCR文件與欄位清單.xlsx`, xlsxBlob);
      }
      // 5. 標準通知信文稿與說明
      bundleZip.file('送案信件通知文稿.txt', buildNoticeText(id, node));

      const outBlob = await bundleZip.generateAsync({ type: 'blob' });
      const filename = `${baseName}_送案完整包_${todayStamp()}.zip`;
      window.FAPGT_XLSX.downloadBlob(outBlob, filename);
      CORE.toast(`送案完整包《${filename}》下載成功！`);
    } catch (err) {
      console.error(err);
      CORE.toast(err?.message || '打包送案完整包失敗');
    }
  }

  function renderBundleCard(id, node, view) {
    if (!node || node.type !== 'outcome' || NO_PPT_OUTCOMES.has(id)) return;
    const bundleSlot = view.querySelector('#v5ResultBundleSlot');
    const extraSlot = view.querySelector('#v5ResultExtraToolsSlot');
    if (bundleSlot && !bundleSlot.querySelector('#btnDownloadBundle')) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.id = 'btnDownloadBundle';
      btn.className = 'btn btn-secondary btn-lg';
      btn.title = '含正式簡報 .pptx、續編草稿 .json、一頁式主管摘要 .html 與標準送案信件文稿';
      btn.textContent = '📦 下載送案完整包 (.zip)';
      btn.addEventListener('click', () => downloadSubmissionBundle(id, node));
      bundleSlot.appendChild(btn);

      if (extraSlot && !extraSlot.querySelector('#btnCopyNoticeText')) {
        extraSlot.innerHTML = `
          <button type="button" class="btn-link" id="btnCopyNoticeText">📋 複製送案信件</button>
          <span aria-hidden="true">・</span>
          <button type="button" class="btn-link" id="btnPrintExecSummary">🖨 列印一頁摘要</button>
        `;
        extraSlot.querySelector('#btnCopyNoticeText')?.addEventListener('click', () => {
          CORE.copyTextToClipboard(buildNoticeText(id, node), '已複製標準送案通知文稿(可直接貼上 Outlook 或 Teams)');
        });
        extraSlot.querySelector('#btnPrintExecSummary')?.addEventListener('click', () => {
          window.FAPGT_QUALITY?.printExecutiveSummary();
        });
      }
      return;
    }

    // 向下相容 fallback(若外部未提供 v5 插槽)
    const grid = window.FAPGT_QUALITY?.ensureProResultContainer(view);
    if (!grid || grid.querySelector('#submissionBundleCard')) return;
    const isOcr = node.kind === 'FAST_OCR';
    const card = document.createElement('section');
    card.id = 'submissionBundleCard';
    card.className = 'bundle-card';
    card.innerHTML = `
      <div class="bundle-head"><h3>送案交接與營運彙整</h3></div>
      <div class="bundle-actions">
        <button type="button" class="btn btn-primary" id="btnDownloadBundle">📦 下載送案完整包 (.zip)</button>
        <button type="button" class="btn btn-secondary" id="btnCopyNoticeText">📋 複製標準送案通知文稿</button>
        <button type="button" class="btn btn-secondary" id="btnPrintExecSummary">🖨 列印／存成 PDF(一頁式主管摘要)</button>
      </div>
    `;
    grid.appendChild(card);
    card.querySelector('#btnDownloadBundle')?.addEventListener('click', () => downloadSubmissionBundle(id, node));
    card.querySelector('#btnCopyNoticeText')?.addEventListener('click', () => {
      CORE.copyTextToClipboard(buildNoticeText(id, node), '已複製標準送案通知文稿(可直接貼上 Outlook 或 Teams)');
    });
    card.querySelector('#btnPrintExecSummary')?.addEventListener('click', () => {
      window.FAPGT_QUALITY?.printExecutiveSummary();
    });
  }

  document.addEventListener('fapgt:render', e => {
    const { id, node, view } = e.detail || {};
    renderBundleCard(id, node, view);
  });

  window.FAPGT_BUNDLE = {
    download: () => {
      const id = CORE.current();
      const node = id ? CORE.NODES[id] : null;
      if (node) return downloadSubmissionBundle(id, node);
    },
    buildNoticeText: () => {
      const id = CORE.current();
      const node = id ? CORE.NODES[id] : null;
      return node ? buildNoticeText(id, node) : '';
    }
  };
})();
