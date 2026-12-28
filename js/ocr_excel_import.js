/* ==========================================================================
   FAPGT — OCR Excel 批次匯入引擎模組（免建置純靜態，支援 file:// 直接開啟）
   涵蓋：XLSX 解析、動態表頭對齊、合併儲存格展開、數值防呆、去重與匯入預覽視窗
   ========================================================================== */
(function (global) {
  'use strict';
  global.FAPGT_MODS = global.FAPGT_MODS || {};
  global.FAPGT_MODS.createOcrExcelImport = function (ctx) {
    const {
      N, $, $$, esc, fmtN,
      blankOcrField, normalizeOcrField, blankDoc, normalizeDoc,
      blankExpansionField, blankExpansionDoc, normalizeExpansionDoc,
      save, MAX_OCR_DOC_VOL, MAX_OCR_PAGES, isStrictPositiveIntStr, render, toast
    } = ctx;
    const S = new Proxy({}, {
      get: (_, p) => ctx.getState()[p],
      set: (_, p, v) => { ctx.getState()[p] = v; return true; },
      has: (_, p) => p in ctx.getState(),
      ownKeys: () => Reflect.ownKeys(ctx.getState()),
      getOwnPropertyDescriptor: (_, p) => Reflect.getOwnPropertyDescriptor(ctx.getState(), p)
    });
  /* ================= OCR Excel 批次匯入 ================= */
  let pendingOcrExcelData = null;

  function xlsxColRefToIndex(ref) {
    const m = String(ref || '').match(/^([A-Z]+)/i);
    if (!m) return 0;
    let idx = 0;
    const letters = m[1].toUpperCase();
    for (let i = 0; i < letters.length; i++) {
      idx = idx * 26 + (letters.charCodeAt(i) - 64);
    }
    return idx - 1;
  }

  function xlsxIndexToColRef(idx) {
    let n = Number(idx) + 1;
    if (!Number.isFinite(n) || n < 1) return 'A';
    let s = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function parseXlsxCellCoord(ref) {
    const m = String(ref || '').trim().match(/^([A-Z]+)(\d+)$/i);
    if (!m) return null;
    return { col: xlsxColRefToIndex(m[1]), row: Number(m[2]) };
  }

  async function parseOcrExcelWorkbook(arrayBuffer) {
    if (typeof window.JSZip !== 'function') throw new Error('系統缺少 Excel 解析元件（JSZip），請重新整理頁面後再試');
    if (!arrayBuffer || arrayBuffer.byteLength === 0) {
      throw new Error('上傳的檔案內容為空白（0 Byte），請確認檔案後重新上傳');
    }
    const headerBytes = new Uint8Array(arrayBuffer.slice(0, 4));
    const isZipMagic = headerBytes.length >= 4 && headerBytes[0] === 0x50 && headerBytes[1] === 0x4b && (headerBytes[2] === 0x03 || headerBytes[2] === 0x05);
    if (!isZipMagic) {
      throw new Error('檔案損毀或並非標準 Excel 活頁簿（.xlsx）格式，請下載頁面上最新的 Excel 範本填寫後重新上傳');
    }

    let zip;
    try {
      zip = await window.JSZip.loadAsync(arrayBuffer);
    } catch (_zipErr) {
      throw new Error('無法讀取此 Excel 檔案（壓縮結構損毀或格式不相容），請使用 Excel 重新另存為「.xlsx 活頁簿」或重新下載範本');
    }
    const parser = new DOMParser();
    const parseXmlChecked = (xmlStr, label) => {
      const doc = parser.parseFromString(xmlStr, 'application/xml');
      if (doc.getElementsByTagName('parsererror').length > 0) {
        throw new Error(`Excel 內部結構異常（${label} XML 解析失敗），請重新下載標準範本填寫`);
      }
      return doc;
    };

    const wbFile = zip.file('xl/workbook.xml');
    const relsFile = zip.file('xl/_rels/workbook.xml.rels');
    if (!wbFile || !relsFile) throw new Error('檔案缺少必要工作表結構，並非標準的 .xlsx Excel 活頁簿');

    const wbDoc = parseXmlChecked(await wbFile.async('string'), '工作簿');
    const relsDoc = parseXmlChecked(await relsFile.async('string'), '關聯表');

    const relMap = {};
    Array.from(relsDoc.getElementsByTagName('Relationship')).forEach(rel => {
      const id = rel.getAttribute('Id');
      let target = rel.getAttribute('Target') || '';
      target = target.replace(/^\/+/, '');
      if (!target.startsWith('xl/')) target = 'xl/' + target;
      relMap[id] = target;
    });

    const sharedStrings = [];
    const ssFile = zip.file('xl/sharedStrings.xml');
    if (ssFile) {
      const ssDoc = parseXmlChecked(await ssFile.async('string'), '文字索引');
      Array.from(ssDoc.getElementsByTagName('si')).forEach(si => {
        const texts = Array.from(si.getElementsByTagName('t')).map(t => t.textContent || '');
        sharedStrings.push(texts.join(''));
      });
    }

    const sheets = [];
    const sheetEls = Array.from(wbDoc.getElementsByTagName('sheet'));
    for (const sEl of sheetEls) {
      const name = sEl.getAttribute('name') || '';
      const rId = sEl.getAttribute('r:id') || sEl.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || '';
      const path = relMap[rId];
      if (!path || !zip.file(path)) continue;
      const wsDoc = parseXmlChecked(await zip.file(path).async('string'), `工作表「${name}」`);

      const rowMap = new Map();
      let autoRow = 0;
      Array.from(wsDoc.getElementsByTagName('row')).forEach(rowEl => {
        autoRow++;
        const rNum = Number(rowEl.getAttribute('r')) || autoRow;
        const cells = [];
        const formulas = [];
        const cellTypes = [];
        Array.from(rowEl.getElementsByTagName('c')).forEach((cEl, cFallback) => {
          const refAttr = cEl.getAttribute('r') || '';
          const colIdx = refAttr ? xlsxColRefToIndex(refAttr) : cFallback;
          const t = cEl.getAttribute('t') || '';
          const fEl = cEl.getElementsByTagName('f')[0];
          if (fEl) formulas[colIdx] = String(fEl.textContent || '').trim();
          cellTypes[colIdx] = t;
          let val = '';
          if (t === 's') {
            const vEl = cEl.getElementsByTagName('v')[0];
            const ssIdx = Number(vEl?.textContent);
            val = Number.isInteger(ssIdx) && sharedStrings[ssIdx] !== undefined ? sharedStrings[ssIdx] : '';
          } else if (t === 'inlineStr') {
            val = Array.from(cEl.getElementsByTagName('t')).map(x => x.textContent || '').join('');
          } else {
            const vEl = cEl.getElementsByTagName('v')[0];
            val = vEl ? (vEl.textContent || '') : '';
          }
          cells[colIdx] = String(val).trim();
        });
        rowMap.set(rNum, { rowNum: rNum, cells, formulas, cellTypes });
      });

      // 展開合併儲存格（例如 D3:D4），將左上角首格內容補入空白合併格並記錄提醒
      const mergeRefs = [];
      Array.from(wsDoc.getElementsByTagName('mergeCell')).forEach(mEl => {
        const ref = String(mEl.getAttribute('ref') || '').trim();
        const parts = ref.split(':');
        if (parts.length !== 2) return;
        const p1 = parseXlsxCellCoord(parts[0]);
        const p2 = parseXlsxCellCoord(parts[1]);
        if (!p1 || !p2) return;
        mergeRefs.push(ref);
        const topRow = rowMap.get(p1.row);
        const topVal = topRow ? String(topRow.cells[p1.col] || '').trim() : '';
        if (!topVal) return;
        for (let rr = p1.row; rr <= p2.row; rr++) {
          for (let cc = p1.col; cc <= p2.col; cc++) {
            if (rr === p1.row && cc === p1.col) continue;
            if (!rowMap.has(rr)) rowMap.set(rr, { rowNum: rr, cells: [], formulas: [], cellTypes: [] });
            const targetRow = rowMap.get(rr);
            if (!String(targetRow.cells[cc] || '').trim()) {
              targetRow.cells[cc] = topVal;
            }
          }
        }
      });

      const rowRecords = Array.from(rowMap.values())
        .sort((a, b) => a.rowNum - b.rowNum)
        .filter(rec => rec.cells.some(v => v && String(v).trim() !== '') || rec.formulas.some(Boolean));
      sheets.push({ name, rows: rowRecords.map(r => r.cells), rowRecords, mergeRefs });
    }
    if (!sheets.length) throw new Error('此 Excel 檔案中沒有任何可讀取的工作表');
    return sheets;
  }

  function normOcrEnum(val, map, allowed) {
    const v = String(val || '').trim();
    if (!v) return '';
    if (map[v]) return map[v];
    if (allowed.includes(v)) return v;
    return v;
  }

  function cleanXlsxHeaderLabel(raw) {
    return String(raw || '')
      .split(/\r?\n/)[0]
      .replace(/\[[^\]]*\]/g, '')
      .replace(/[（()）\s:：*＊]/g, '')
      .trim();
  }

  function resolveStatSheetHeaderMap(headerCells) {
    const map = {};
    const legacyUnitCols = { hasLegacyDeptAsColA: false, hasLegacySection: false, hasLegacyContactName: false };
    (headerCells || []).forEach((raw, idx) => {
      const h = cleanXlsxHeaderLabel(raw);
      if (!h) return;
      if (h.includes('使用所屬總處') || h === '所屬總處' || h === '總處') {
        if (map.unitDivision === undefined) map.unitDivision = idx;
      } else if (h.includes('使用單位處/部') || h.includes('使用單位處部')) {
        if (map.unitDept === undefined) { map.unitDept = idx; legacyUnitCols.hasLegacyDeptAsColA = true; }
      } else if (h.includes('使用處部') || h === '處部' || h === '處/部') {
        if (map.unitDept === undefined) map.unitDept = idx;
      } else if (h.includes('使用單位科別') || h.includes('使用科別') || h === '科別') {
        if (map.unitSectionLegacy === undefined) { map.unitSectionLegacy = idx; legacyUnitCols.hasLegacySection = true; }
      } else if (h.includes('預計驗測人員類別') || h.includes('驗測人員類別') || h.includes('人員類別')) {
        if (map.unitTesterRole === undefined) map.unitTesterRole = idx;
      } else if (h.includes('驗測窗口姓名') || h.includes('窗口姓名')) {
        if (map.unitContactLegacy === undefined) { map.unitContactLegacy = idx; legacyUnitCols.hasLegacyContactName = true; }
      } else if (h === '文件名稱' || h.endsWith('文件名稱')) {
        if (map.docName === undefined) map.docName = idx;
      } else if (h.includes('是否為文字') || h.includes('欄位辨識')) {
        if (map.isOcr === undefined) map.isOcr = idx;
      } else if (h.includes('每月文件數量') || h.includes('每月文件量') || h.includes('每月大約幾份') || h.includes('月處理量') || h.includes('每月件數')) {
        if (map.volume === undefined) map.volume = idx;
      } else if (h.includes('手寫比例') || h.includes('印刷體或手寫') || h.includes('字體型態')) {
        if (map.printed === undefined) map.printed = idx;
      } else if (h.includes('是否清晰') || h.includes('肉眼能否清楚') || h.includes('清楚看懂') || h.includes('清晰度')) {
        if (map.clear === undefined) map.clear = idx;
      } else if (h.includes('版面複雜度') || h === '複雜度') {
        if (map.complexity === undefined) map.complexity = idx;
      } else if (h.includes('每份平均頁數') || h.includes('平均頁數')) {
        if (map.avgPages === undefined) map.avgPages = idx;
      } else if (h.includes('參考單價') || h.includes('辨識單價')) {
        if (map.unitCostPerPage === undefined) map.unitCostPerPage = idx;
      } else if (h.includes('預計辨識時間') || h.includes('預計辨識秒數') || h.includes('辨識秒數')) {
        if (map.expectedSeconds === undefined) map.expectedSeconds = idx;
      } else if (h.includes('1.文件來源') || h.includes('文件來源A') || h.includes('串接輸入系統')) {
        if (map.inputSystem === undefined) map.inputSystem = idx;
      } else if (h.includes('4.接收儲存位置') || h.includes('接收儲存位置D') || h.includes('串接輸出系統')) {
        if (map.outputSystem === undefined) map.outputSystem = idx;
      } else if (h.includes('2.2.1') || h.includes('A→B2')) {
        if (map.transferAB2 === undefined) map.transferAB2 = idx;
      } else if (h.includes('2.2.2') || h.includes('儲存位置B2')) {
        if (map.storageB2 === undefined) map.storageB2 = idx;
      } else if (h.includes('2.1.1') || h.includes('A→B1')) {
        if (map.transferAB1 === undefined) map.transferAB1 = idx;
      } else if (h.includes('2.1.2') || h.includes('儲存位置B1')) {
        if (map.storageB1 === undefined) map.storageB1 = idx;
      } else if (h.includes('3.1') || h.includes('B2→C')) {
        if (map.transferB2C === undefined) map.transferB2C = idx;
      } else if (h.includes('3.4') || h.includes('C→D')) {
        if (map.transferCD === undefined) map.transferCD = idx;
      }
    });

    const missingRequired = [];
    if (map.docName === undefined) missingRequired.push('文件名稱');
    if (map.isOcr === undefined) missingRequired.push('是否為文字/欄位辨識(OCR)');

    const expectedOrder = [
      ['docName', 3, '文件名稱'],
      ['isOcr', 4, '是否為文字/欄位辨識(OCR)'],
      ['volume', 5, '每月大約幾份'],
      ['printed', 6, '擷取欄位印刷體或手寫居多'],
      ['clear', 7, '肉眼能否清楚看懂'],
      ['complexity', 8, '版面複雜度'],
      ['avgPages', 9, '每份平均頁數(單面)'],
      ['unitCostPerPage', 10, '每頁(單面)參考單價']
    ];
    const reorderedCols = expectedOrder
      .filter(([key, stdIdx]) => map[key] !== undefined && map[key] !== stdIdx)
      .map(([key, _stdIdx, label]) => `「${label}」位於 ${xlsxIndexToColRef(map[key])} 欄`);

    return { map, missingRequired, reorderedCols, legacyUnitCols };
  }

  function resolveFieldSheetHeaderMap(headerCells) {
    const map = {};
    (headerCells || []).forEach((raw, idx) => {
      const h = cleanXlsxHeaderLabel(raw);
      if (!h) return;
      if (h === '文件名稱' || h.startsWith('文件名稱')) {
        if (map.docName === undefined) map.docName = idx;
      } else if (h.includes('欲擷取欄位名稱') || h.includes('辨識欄位名稱') || h === '欄位名稱') {
        if (map.fieldName === undefined) map.fieldName = idx;
      } else if (h.includes('機敏資料') || h.includes('是否有個資') || h.includes('個人資料')) {
        if (map.hasPii === undefined) map.hasPii = idx;
      } else if (h.includes('需遮蔽內容') || h.includes('遮蔽說明')) {
        if (map.maskedContent === undefined) map.maskedContent = idx;
      } else if (h.includes('正確答案範例') || h.includes('答案範例')) {
        if (map.exampleAnswer === undefined) map.exampleAnswer = idx;
      } else if (h.includes('備註')) {
        if (map.notes === undefined) map.notes = idx;
      }
    });
    return map;
  }

  function parseExcelPositiveIntegerCell(rawVal, maxVal) {
    const raw = String(rawVal ?? '').trim();
    if (!raw) return { empty: true, ok: true, value: '' };
    const cleaned = raw.replace(/,/g, '');
    if (/^[1-9]\d*$/.test(cleaned)) {
      const n = Number(cleaned);
      if (Number.isSafeInteger(n) && n > 0 && n <= maxVal) {
        return { empty: false, ok: true, value: String(n) };
      }
      return { empty: false, ok: false, value: '', reason: `數值「${raw}」超出上限（最高 ${fmtN(maxVal, 0)}）` };
    }
    if (/^-?\d+\.\d+$/.test(cleaned)) {
      return { empty: false, ok: false, value: '', reason: `數值「${raw}」含有小數（須填大於 0 的正整數，系統不自動四捨五入）` };
    }
    if (cleaned === '0' || /^-\d+$/.test(cleaned)) {
      return { empty: false, ok: false, value: '', reason: `數值「${raw}」須為大於 0 的正整數（不可填 0 或負數）` };
    }
    return { empty: false, ok: false, value: '', reason: `內容「${raw}」不是有效的阿拉伯數字正整數` };
  }

  function parseExcelNonNegNumberCell(rawVal, maxVal = 3600) {
    const raw = String(rawVal ?? '').trim();
    if (!raw) return { empty: true, ok: true, value: '' };
    const cleaned = raw.replace(/,/g, '').replace(/秒.*$/, '').trim();
    if (/^\d+(\.\d+)?$/.test(cleaned)) {
      const n = Number(cleaned);
      if (Number.isFinite(n) && n >= 0 && n <= maxVal) {
        return { empty: false, ok: true, value: String(n) };
      }
      return { empty: false, ok: false, value: '', reason: `數值「${raw}」超出上限（最高 ${fmtN(maxVal, 0)}）` };
    }
    return { empty: false, ok: false, value: '', reason: `內容「${raw}」須為 0 以上的數字` };
  }

  function extractOcrExcelData(sheets) {
    const statSheet = sheets.find(s => s.name.includes('單位與文件')) ||
      sheets.find(s => s.rowRecords?.[0] && s.rowRecords[0].cells.some(c => String(c || '').includes('文件名稱') && s.rowRecords[0].cells.some(c2 => String(c2 || '').includes('每月')))) ||
      sheets[1] || sheets[0];
    const fieldSheet = sheets.find(s => s !== statSheet && (s.name.includes('辨識欄位') || (s.rowRecords?.[0] && s.rowRecords[0].cells.some(c => String(c || '').includes('擷取欄位'))))) ||
      (sheets.length >= 3 ? sheets[2] : null);

    if (!statSheet || !Array.isArray(statSheet.rowRecords) || !statSheet.rowRecords.length) {
      throw new Error('找不到「01_單位與文件統計」工作表或工作表內容為空白，請使用標準 Excel 範本');
    }

    const statSheetTitle = statSheet.name || '01_單位與文件統計';
    const headerRec = statSheet.rowRecords[0];
    const { map: colMap, missingRequired, reorderedCols, legacyUnitCols } = resolveStatSheetHeaderMap(headerRec.cells);
    if (missingRequired.length) {
      throw new Error(`「${statSheetTitle}」第 ${headerRec.rowNum} 列表頭結構不符：缺少必要欄位（${missingRequired.join('、')}）。請勿刪除必填表頭，或重新下載標準範本填寫`);
    }

    const isExampleRow = (cells, recIdx) => {
      if (recIdx === 0) return true;
      const joined = (cells || []).filter(Boolean).join(' ');
      if (recIdx === 1 && (joined.includes('例：') || joined.includes('選：') || joined.includes('1=純印刷體'))) return true;
      return false;
    };

    const warnings = [];
    if (reorderedCols.length) {
      warnings.push(`【表頭自動對齊】偵測到「${statSheetTitle}」欄位順序與標準範本不同（${reorderedCols.join('、')}），系統已自動依第 1 列表頭名稱對齊讀取。`);
    }
    if (Array.isArray(statSheet.mergeRefs) && statSheet.mergeRefs.length) {
      warnings.push(`【合併儲存格提醒】偵測到「${statSheetTitle}」含有合併儲存格（${statSheet.mergeRefs.join('、')}），已自動沿用合併區塊首格內容。`);
    }

    const getCell = (rec, key) => {
      const cIdx = colMap[key];
      if (cIdx === undefined) return { val: '', coord: '', formula: '', cellType: '' };
      return {
        val: String(rec.cells[cIdx] ?? '').trim(),
        coord: `${xlsxIndexToColRef(cIdx)}${rec.rowNum}`,
        formula: rec.formulas?.[cIdx] || '',
        cellType: rec.cellTypes?.[cIdx] || ''
      };
    };

    const allParsedRows = [];
    let legacyUnitValueSeen = false;

    statSheet.rowRecords.forEach((rec, recIdx) => {
      if (isExampleRow(rec.cells, recIdx)) return;
      const rowNum = rec.rowNum;
      const hasAnyValue = rec.cells.some(v => String(v || '').trim() !== '');
      if (!hasAnyValue) return;

      const divCell = getCell(rec, 'unitDivision');
      const deptCell = getCell(rec, 'unitDept');
      const secLegacyCell = getCell(rec, 'unitSectionLegacy');
      const roleCell = getCell(rec, 'unitTesterRole');
      const contactLegacyCell = getCell(rec, 'unitContactLegacy');
      const docCell = getCell(rec, 'docName');

      if (!docCell.val) {
        warnings.push(`「${statSheetTitle}」第 ${rowNum} 列（儲存格 ${docCell.coord || `D${rowNum}`}）：缺少必填「文件名稱」，已略過此列`);
        return;
      }

      if ((legacyUnitCols.hasLegacyDeptAsColA || legacyUnitCols.hasLegacySection || legacyUnitCols.hasLegacyContactName) &&
          (deptCell.val || secLegacyCell.val || contactLegacyCell.val)) {
        legacyUnitValueSeen = true;
      }
      const division = divCell.val;
      const dept = deptCell.val;
      const testerName = roleCell.val;
      const legacySection = secLegacyCell.val;
      const legacyContactName = contactLegacyCell.val;

      // 檢查公式無快取結果或公式錯誤 (#VALUE!, #REF!, #DIV/0!, #NAME?)
      rec.cells.forEach((cellVal, cIdx) => {
        const fExpr = rec.formulas?.[cIdx];
        const cType = rec.cellTypes?.[cIdx];
        const coord = `${xlsxIndexToColRef(cIdx)}${rowNum}`;
        if (cType === 'e' || /^#(VALUE!|REF!|DIV\/0!|NAME\?|N\/A|NUM!|NULL!)$/i.test(String(cellVal || ''))) {
          warnings.push(`「${statSheetTitle}」第 ${rowNum} 列（儲存格 ${coord}）「${docCell.val}」：公式計算結果錯誤（${cellVal || '公式異常'}），該欄已留白`);
        } else if (fExpr && !String(cellVal ?? '').trim()) {
          warnings.push(`「${statSheetTitle}」第 ${rowNum} 列（儲存格 ${coord}）「${docCell.val}」：含有公式「=${fExpr}」但尚未儲存計算結果，請於 Excel 儲存後再匯入或於網頁補填`);
        }
      });

      const isOcrCell = getCell(rec, 'isOcr');
      const normIsOcr = normOcrEnum(isOcrCell.val, { '是': '是', '否': '否', 'Y': '是', 'N': '否', 'y': '是', 'n': '否' }, ['是', '否']);
      const isOcr = ['是', '否'].includes(normIsOcr) ? normIsOcr : '';
      if (isOcrCell.val && !isOcr) {
        warnings.push(`「${statSheetTitle}」第 ${rowNum} 列（儲存格 ${isOcrCell.coord}）「${docCell.val}」：是否為文字/欄位辨識填寫「${isOcrCell.val}」無效（僅限：是／否），已留白待選`);
      } else if (!isOcrCell.val) {
        warnings.push(`「${statSheetTitle}」第 ${rowNum} 列（儲存格 ${isOcrCell.coord}）「${docCell.val}」：尚未填寫「是否為文字/欄位辨識(OCR)」`);
      }

      const volCell = getCell(rec, 'volume');
      const volParsed = parseExcelPositiveIntegerCell(volCell.val, MAX_OCR_DOC_VOL);
      const volume = volParsed.ok ? volParsed.value : '';
      if (!volParsed.ok) {
        warnings.push(`「${statSheetTitle}」第 ${rowNum} 列（儲存格 ${volCell.coord}）「${docCell.val}」：每月文件數量${volParsed.reason}，已留白待修正`);
      } else if (isOcr === '是' && volParsed.empty) {
        warnings.push(`「${statSheetTitle}」第 ${rowNum} 列（儲存格 ${volCell.coord}）「${docCell.val}」：每月文件數量為必填正整數，尚未填寫`);
      }

      const prtCell = getCell(rec, 'printed');
      const rawPrinted = normOcrEnum(prtCell.val, { '純印刷體': '是', '純印刷體為主': '是', '大量手寫': '否', '手寫過多': '否', '手寫文字過多': '否' }, ['是', '少量手寫', '否']);
      const printed = ['是', '少量手寫', '否'].includes(rawPrinted) ? rawPrinted : '';
      if (prtCell.val && !printed) {
        warnings.push(`「${statSheetTitle}」第 ${rowNum} 列（儲存格 ${prtCell.coord}）「${docCell.val}」：印刷體或手寫填寫「${prtCell.val}」不在允許選項內（請選：是／少量手寫／否），已留白待選`);
      }

      const clrCell = getCell(rec, 'clear');
      const rawClear = normOcrEnum(clrCell.val, { '清楚': '是', '不清楚': '否' }, ['是', '否']);
      const clear = ['是', '否'].includes(rawClear) ? rawClear : '';
      if (clrCell.val && !clear) {
        warnings.push(`「${statSheetTitle}」第 ${rowNum} 列（儲存格 ${clrCell.coord}）「${docCell.val}」：肉眼能否清楚看懂填寫「${clrCell.val}」不在允許選項內（請選：是／否），已留白待選`);
      }

      const cmpCell = getCell(rec, 'complexity');
      const rawComplexity = normOcrEnum(cmpCell.val, { '簡單': '低', '中等': '中', '較複雜': '高' }, ['低', '中', '高']);
      const complexity = ['低', '中', '高'].includes(rawComplexity) ? rawComplexity : '';
      if (cmpCell.val && !complexity) {
        warnings.push(`「${statSheetTitle}」第 ${rowNum} 列（儲存格 ${cmpCell.coord}）「${docCell.val}」：版面複雜度填寫「${cmpCell.val}」不在允許選項內（請選：低／中／高），已留白待選`);
      }

      const pagesCell = getCell(rec, 'avgPages');
      const pagesParsed = parseExcelPositiveIntegerCell(pagesCell.val, MAX_OCR_PAGES);
      const avgPages = pagesParsed.ok ? pagesParsed.value : '';
      if (!pagesParsed.ok) {
        warnings.push(`「${statSheetTitle}」第 ${rowNum} 列（儲存格 ${pagesCell.coord}）「${docCell.val}」：每份平均頁數(單面)${pagesParsed.reason}，已留白待修正`);
      }

      const costCell = getCell(rec, 'unitCostPerPage');
      const costRaw = costCell.val.replace(/元.*$/, '').trim();
      const unitCostPerPage = (costRaw === '1' || costRaw === '3') ? costRaw : '';
      if (costCell.val && !unitCostPerPage) {
        warnings.push(`「${statSheetTitle}」第 ${rowNum} 列（儲存格 ${costCell.coord}）「${docCell.val}」：每頁參考單價填寫「${costCell.val}」不在允許選項內（僅支援 1 或 3 元），已留白待選`);
      }

      const secCell = getCell(rec, 'expectedSeconds');
      const secParsed = parseExcelNonNegNumberCell(secCell.val, 3600);
      const expectedSeconds = secParsed.ok ? secParsed.value : '';
      if (!secParsed.ok) {
        warnings.push(`「${statSheetTitle}」第 ${rowNum} 列（儲存格 ${secCell.coord}）「${docCell.val}」：預計辨識秒數${secParsed.reason}，已留白`);
      }

      const inputSystem = getCell(rec, 'inputSystem').val;
      const outputSystem = getCell(rec, 'outputSystem').val;
      const transferAB2 = getCell(rec, 'transferAB2').val;
      const storageB2 = getCell(rec, 'storageB2').val;
      const transferAB1 = getCell(rec, 'transferAB1').val;
      const storageB1 = getCell(rec, 'storageB1').val;
      const transferB2C = getCell(rec, 'transferB2C').val;
      const transferCD = getCell(rec, 'transferCD').val;

      if (isOcr === '是') {
        const missingSys = [];
        if (!inputSystem) missingSys.push('1.文件來源(A)');
        if (!transferAB2) missingSys.push('2.2.1傳輸(A→B2)');
        if (!storageB2) missingSys.push('2.2.2儲存(B2)');
        if (!transferAB1) missingSys.push('2.1.1傳輸(A→B1)');
        if (!storageB1) missingSys.push('2.1.2儲存(B1)');
        if (!transferB2C) missingSys.push('3.1傳輸(B2→C)');
        if (!transferCD) missingSys.push('3.4傳送(C→D)');
        if (!outputSystem) missingSys.push('4.接收位置(D)');
        if (missingSys.length) {
          warnings.push(`「${statSheetTitle}」第 ${rowNum} 列「${docCell.val}」：尚有串接／儲存位置未填（${missingSys.join('、')}），匯入後請於卡片補齊`);
        }
      }

      const rowSignature = JSON.stringify([
        division, dept, testerName, legacySection, legacyContactName, docCell.val,
        isOcr, volume, printed, clear, complexity, avgPages, unitCostPerPage, expectedSeconds,
        inputSystem, outputSystem, transferAB2, storageB2, transferAB1, storageB1, transferB2C, transferCD
      ]);

      allParsedRows.push({
        rowNum,
        rowSignature,
        division,
        dept,
        testerName,
        legacySection,
        legacyContactName,
        docName: docCell.val,
        isOcr,
        volume,
        printed,
        clear,
        complexity,
        avgPages,
        unitCostPerPage,
        expectedSeconds,
        inputSystem,
        outputSystem,
        transferAB2,
        storageB2,
        transferAB1,
        storageB1,
        transferB2C,
        transferCD
      });
    });

    if (!allParsedRows.length) {
      throw new Error(`「${statSheetTitle}」中沒有可匯入的有效文件資料列（請於第 3 列起填寫「文件名稱」與規格）`);
    }

    if (legacyUnitValueSeen) {
      warnings.push('【舊版單位欄位對應提醒】偵測到舊版表頭（使用單位處/部、科別、驗測窗口姓名）：已將「處/部」對應至「使用處部」，不會誤填至「使用所屬總處」，亦不會將「窗口人名」誤填為「預計驗測人員類別」；匯入後請至基本資料頁補選總處與人員類別（建議下載新版範本）。');
    }

    // 偵測完全重複統計列 (D11)
    const seenSigFirstRow = new Map();
    const dedupedRows = [];
    let exactDuplicateRowCount = 0;
    allParsedRows.forEach(r => {
      if (seenSigFirstRow.has(r.rowSignature)) {
        exactDuplicateRowCount++;
        const firstR = seenSigFirstRow.get(r.rowSignature);
        warnings.push(`「${statSheetTitle}」第 ${r.rowNum} 列與第 ${firstR} 列內容完全相同（「${r.docName}」），預設已排除重複列避免月處理量重複加總（可於下方勾選調整）`);
      } else {
        seenSigFirstRow.set(r.rowSignature, r.rowNum);
        dedupedRows.push(r);
      }
    });

    // 解析欄位明細表並進行重複欄位去重與衝突處理 (D11, D13)
    const fieldsByDoc = {};
    let totalFieldCount = 0;
    let duplicateFieldCount = 0;
    if (fieldSheet && Array.isArray(fieldSheet.rowRecords) && fieldSheet.rowRecords.length) {
      const fSheetTitle = fieldSheet.name || '02_辨識欄位明細';
      const fHeaderRec = fieldSheet.rowRecords[0];
      const fMap = resolveFieldSheetHeaderMap(fHeaderRec.cells);
      const hasDataRows = fieldSheet.rowRecords.some((rec, idx) => !isExampleRow(rec.cells, idx) && rec.cells.some(v => String(v || '').trim() !== ''));
      if (hasDataRows && (fMap.docName === undefined || fMap.fieldName === undefined)) {
        const missF = [];
        if (fMap.docName === undefined) missF.push('文件名稱');
        if (fMap.fieldName === undefined) missF.push('欲擷取欄位名稱');
        throw new Error(`「${fSheetTitle}」第 ${fHeaderRec.rowNum} 列表頭缺少必要欄位（${missF.join('、')}），請確認表頭名稱後重新上傳`);
      }
      if (Array.isArray(fieldSheet.mergeRefs) && fieldSheet.mergeRefs.length) {
        warnings.push(`【合併儲存格提醒】偵測到「${fSheetTitle}」含有合併儲存格（${fieldSheet.mergeRefs.join('、')}），已自動沿用首格內容。`);
      }

      const piiRank = { '有': 3, '有_不需遮蔽': 2, '無': 1, '': 0 };
      fieldSheet.rowRecords.forEach((rec, recIdx) => {
        if (isExampleRow(rec.cells, recIdx)) return;
        const rowNum = rec.rowNum;
        if (!rec.cells.some(v => String(v || '').trim() !== '')) return;
        const fGet = (k) => {
          const ci = fMap[k];
          return ci === undefined ? { val: '', coord: '' } : { val: String(rec.cells[ci] ?? '').trim(), coord: `${xlsxIndexToColRef(ci)}${rowNum}` };
        };
        const dCell = fGet('docName');
        const nCell = fGet('fieldName');
        if (!dCell.val || !nCell.val) {
          warnings.push(`「${fSheetTitle}」第 ${rowNum} 列：缺少「${!dCell.val ? '文件名稱' : '欲擷取欄位名稱'}」（儲存格 ${!dCell.val ? (dCell.coord || `A${rowNum}`) : (nCell.coord || `B${rowNum}`)}），已略過該列`);
          return;
        }
        const pCell = fGet('hasPii');
        const rawPii = normOcrEnum(pCell.val, {
          '無個資': '無',
          '無機敏資料': '無',
          '無機敏資料(含個資)': '無',
          '否': '無',
          '有個資': '有',
          '有機敏資料': '有',
          '有機敏資料(含個資)': '有',
          '是': '有',
          '有個資(需遮蔽)': '有',
          '有個資 (需遮蔽)': '有',
          '有機敏資料(需遮蔽)': '有',
          '有機敏資料(含個資)(需遮蔽)': '有',
          '有機敏資料(含個資) (需遮蔽)': '有',
          '有個資(不需遮蔽)': '有_不需遮蔽',
          '有個資 (不需遮蔽)': '有_不需遮蔽',
          '有機敏資料(不需遮蔽)': '有_不需遮蔽',
          '有機敏資料(含個資)(不需遮蔽)': '有_不需遮蔽',
          '有機敏資料(含個資) (不需遮蔽)': '有_不需遮蔽'
        }, ['無', '有', '有_不需遮蔽']);
        const hasPii = ['無', '有', '有_不需遮蔽'].includes(rawPii) ? rawPii : '';
        if (pCell.val && !hasPii) {
          warnings.push(`「${fSheetTitle}」第 ${rowNum} 列（儲存格 ${pCell.coord}）「${dCell.val} - ${nCell.val}」：是否含機敏資料(含個資)填寫「${pCell.val}」不在允許選項內（請選：無機敏資料(含個資)／有機敏資料(含個資)(需遮蔽)／有機敏資料(含個資)(不需遮蔽)），已留白待確認`);
        }
        const maskedContent = hasPii === '有' ? fGet('maskedContent').val : '';
        const exampleAnswer = fGet('exampleAnswer').val;
        const notes = fGet('notes').val;

        if (!fieldsByDoc[dCell.val]) fieldsByDoc[dCell.val] = [];
        const existingIdx = fieldsByDoc[dCell.val].findIndex(item => item.name === nCell.val);
        if (existingIdx >= 0) {
          duplicateFieldCount++;
          const prev = fieldsByDoc[dCell.val][existingIdx];
          const isSame = prev.hasPii === hasPii && prev.maskedContent === maskedContent && prev.exampleAnswer === exampleAnswer && prev.notes === notes;
          if (isSame) {
            warnings.push(`「${fSheetTitle}」第 ${rowNum} 列（儲存格 ${nCell.coord}）：文件「${dCell.val}」重複出現相同欄位「${nCell.val}」，已自動合併去重`);
          } else {
            if ((piiRank[hasPii] || 0) > (piiRank[prev.hasPii] || 0)) prev.hasPii = hasPii;
            if (prev.hasPii === '有') {
              prev.maskedContent = Array.from(new Set([prev.maskedContent, maskedContent].filter(Boolean))).join('；');
            }
            prev.exampleAnswer = prev.exampleAnswer || exampleAnswer;
            prev.notes = Array.from(new Set([prev.notes, notes].filter(Boolean))).join('；');
            warnings.push(`「${fSheetTitle}」第 ${rowNum} 列（儲存格 ${nCell.coord}）：文件「${dCell.val}」重複欄位「${nCell.val}」設定不一致，已合併並從嚴保留機敏資料設定，匯入後請確認`);
          }
          return;
        }
        fieldsByDoc[dCell.val].push({ name: nCell.val, hasPii, maskedContent, exampleAnswer, notes });
        totalFieldCount++;
      });
    }

    const docNamesSet = new Set(allParsedRows.map(r => r.docName));
    Object.keys(fieldsByDoc).forEach(dn => {
      if (!docNamesSet.has(dn)) {
        warnings.push(`欄位明細表中的文件「${dn}」（共 ${fieldsByDoc[dn].length} 個欄位）在統計表中找不到對應文件名稱，該組欄位未匯入`);
      }
    });

    const buildUnitsFromRows = (rows) => {
      const unitsMap = new Map();
      rows.forEach(r => {
        if (r.division || r.dept || r.testerName || r.legacySection || r.legacyContactName) {
          const key = `${r.division}||${r.dept}||${r.testerName}`;
          if (!unitsMap.has(key)) {
            unitsMap.set(key, {
              division: r.division,
              dept: r.dept,
              testerName: r.testerName,
              _legacySection: r.legacySection || '',
              _legacyContactName: r.legacyContactName || ''
            });
          }
        }
      });
      return Array.from(unitsMap.values());
    };

    const uniqueUnits = buildUnitsFromRows(allParsedRows);
    const hasDuplicateDocNamesAfterDedup = dedupedRows.length > new Set(dedupedRows.map(r => r.docName)).size;
    const hasDuplicateDocNamesAll = allParsedRows.length > docNamesSet.size;

    return {
      allParsedRows,
      dedupedRows,
      rawRows: dedupedRows,
      exactDuplicateRowCount,
      duplicateFieldCount,
      fieldsByDoc,
      totalFieldCount,
      uniqueUnits,
      uniqueDocCount: docNamesSet.size,
      hasDuplicateDocNames: hasDuplicateDocNamesAfterDedup,
      hasDuplicateDocNamesAll,
      legacyUnitValueSeen,
      warnings
    };
  }

  function getActiveExcelStatRows(data, dedupExactRows = true) {
    return dedupExactRows ? (data.dedupedRows || data.rawRows || []) : (data.allParsedRows || data.rawRows || []);
  }

  function buildOcrDocsFromExcel(data, mergeMode, dedupExactRows = true) {
    const activeRows = getActiveExcelStatRows(data, dedupExactRows);
    const mergeUniqueStr = (arr) => Array.from(new Set(arr.filter(Boolean))).join('、');
    const complexityRank = { '高': 3, '中': 2, '低': 1, '': 0 };
    const hasDupNames = activeRows.length > new Set(activeRows.map(r => r.docName)).size;

    if (mergeMode === 'split') {
      return activeRows.map(r => {
        const unitLabel = [r.division, r.dept, r.legacySection].filter(Boolean).join('-');
        const finalName = hasDupNames && unitLabel ? `${r.docName}（${unitLabel}）` : r.docName;
        const fields = (data.fieldsByDoc[r.docName] || []).map(normalizeOcrField);
        const noB1 = r.transferAB1 === '無' && r.storageB1 === '無';
        return normalizeDoc({
          name: finalName,
          sourceA: r.inputSystem,
          noBranchB1: noB1,
          transferAB1: r.transferAB1,
          storageB1: r.storageB1,
          transferAB2: r.transferAB2,
          storageB2: r.storageB2,
          transferB2C: r.transferB2C,
          transferCD: r.transferCD,
          storageD: r.outputSystem,
          inputSystem: r.inputSystem,
          outputSystem: r.outputSystem,
          isOcr: r.isOcr,
          volume: r.volume,
          printed: r.printed,
          clear: r.clear,
          complexity: r.complexity,
          avgPages: r.avgPages,
          unitCostPerPage: r.unitCostPerPage,
          expectedSeconds: r.expectedSeconds,
          targetFields: fields.length ? fields : [blankOcrField()],
          _collapsed: true
        });
      });
    }

    // mergeMode === 'merge'
    const grouped = new Map();
    activeRows.forEach(r => {
      if (!grouped.has(r.docName)) grouped.set(r.docName, []);
      grouped.get(r.docName).push(r);
    });

    const docs = [];
    grouped.forEach((rows, docName) => {
      const validVolRows = rows.filter(r => isStrictPositiveIntStr(r.volume, MAX_OCR_DOC_VOL));
      const allVolsValid = validVolRows.length === rows.length && rows.length > 0;
      const totalVol = validVolRows.reduce((sum, r) => sum + Number(r.volume), 0);
      const firstNonEmpty = (k) => (rows.find(r => r[k]) || {})[k] || '';
      const hardestComplexity = rows.reduce((best, r) => (
        (complexityRank[r.complexity] || 0) > (complexityRank[best] || 0) ? r.complexity : best
      ), '');
      const fields = (data.fieldsByDoc[docName] || []).map(normalizeOcrField);
      const mergedIn = mergeUniqueStr(rows.map(r => r.inputSystem));
      const mergedOut = mergeUniqueStr(rows.map(r => r.outputSystem));
      const mergedAB1 = mergeUniqueStr(rows.map(r => r.transferAB1));
      const mergedB1 = mergeUniqueStr(rows.map(r => r.storageB1));
      docs.push(normalizeDoc({
        name: docName,
        sourceA: mergedIn,
        noBranchB1: mergedAB1 === '無' && mergedB1 === '無',
        transferAB1: mergedAB1,
        storageB1: mergedB1,
        transferAB2: mergeUniqueStr(rows.map(r => r.transferAB2)),
        storageB2: mergeUniqueStr(rows.map(r => r.storageB2)),
        transferB2C: mergeUniqueStr(rows.map(r => r.transferB2C)),
        transferCD: mergeUniqueStr(rows.map(r => r.transferCD)),
        storageD: mergedOut,
        inputSystem: mergedIn,
        outputSystem: mergedOut,
        isOcr: rows.some(r => r.isOcr === '否') && !rows.some(r => r.isOcr === '是') ? '否' : firstNonEmpty('isOcr'),
        volume: allVolsValid && totalVol > 0 ? String(totalVol) : '',
        printed: rows.some(r => r.printed === '否') ? '否' : (rows.some(r => r.printed === '少量手寫') ? '少量手寫' : firstNonEmpty('printed')),
        clear: rows.some(r => r.clear === '否') ? '否' : firstNonEmpty('clear'),
        complexity: hardestComplexity || firstNonEmpty('complexity'),
        avgPages: firstNonEmpty('avgPages'),
        unitCostPerPage: rows.some(r => r.unitCostPerPage === '3') ? '3' : firstNonEmpty('unitCostPerPage'),
        expectedSeconds: firstNonEmpty('expectedSeconds'),
        targetFields: fields.length ? fields : [blankOcrField()],
        _collapsed: true
      }));
    });
    return docs;
  }

  function buildExpansionDocsFromExcel(data, mergeMode, targetListKey, dedupExactRows = true) {
    const baseDocs = buildOcrDocsFromExcel(data, mergeMode, dedupExactRows);
    if (targetListKey === 'new') {
      // D03：擴充案「本次新增文件」與新案一致，保留完整 OCR 規格與串接欄位供快篩檢核
      return baseDocs;
    }
    return baseDocs.map(doc => {
      const validFields = (doc.targetFields || []).filter(f => String(f.name || '').trim());
      const fieldItems = validFields.length
        ? validFields.map(f => Object.assign(blankExpansionField('保留'), { name: f.name }))
        : [blankExpansionField('保留')];
      return normalizeExpansionDoc({
        name: doc.name,
        fields: validFields.map(f => f.name).join('、'),
        fieldItems,
        targetFields: doc.targetFields
      });
    });
  }

  function mergeDocListWithConflictPolicy(existingList, incomingList, policy = 'skip') {
    if (policy === 'keep_both') return [...existingList, ...incomingList];
    const result = existingList.map(d => JSON.parse(JSON.stringify(d)));
    const nameIdxMap = new Map();
    result.forEach((d, idx) => {
      const k = String(d.name || '').trim();
      if (k && !nameIdxMap.has(k)) nameIdxMap.set(k, idx);
    });
    let skipped = 0;
    let overwritten = 0;
    let added = 0;
    incomingList.forEach(doc => {
      const k = String(doc.name || '').trim();
      if (k && nameIdxMap.has(k)) {
        if (policy === 'overwrite') {
          result[nameIdxMap.get(k)] = doc;
          overwritten++;
        } else {
          skipped++;
        }
      } else {
        result.push(doc);
        if (k) nameIdxMap.set(k, result.length - 1);
        added++;
      }
    });
    return { result, skipped, overwritten, added };
  }

  function renderOcrExcelModalBody() {
    const body = $('#ocrExcelModalBody');
    if (!body || !pendingOcrExcelData) return;
    const d = pendingOcrExcelData;
    const isExp = S.ocr.isExpansion === '是';
    const expTarget = ($('input[name="ocrExcelExpTarget"]:checked')?.value) || 'new';
    const dedupExactEl = $('#ocrExcelDedupExact');
    const dedupExact = dedupExactEl ? dedupExactEl.checked : true;
    const activeRows = getActiveExcelStatRows(d, dedupExact);
    const hasDupDocNames = activeRows.length > new Set(activeRows.map(r => r.docName)).size;
    const mergeMode = ($('input[name="ocrExcelMergeMode"]:checked')?.value) || 'merge';
    const targetArr = isExp
      ? (expTarget === 'previous' ? (S.ocr.previousDocuments || []) : (S.ocr.newDocuments || []))
      : (S.ocr.docs || []);
    const existingNamedDocs = targetArr.filter(x => String(x.name || '').trim());
    const hasOnlyBlankDoc = existingNamedDocs.length === 0 && (targetArr.length === 0 || (targetArr.length === 1 && !targetArr[0].volume));
    const writeMode = ($('input[name="ocrExcelWriteMode"]:checked')?.value) || (hasOnlyBlankDoc ? 'replace' : 'append');
    const conflictPolicy = ($('input[name="ocrExcelConflictPolicy"]:checked')?.value) || 'skip';
    const syncUnitsDocs = d.uniqueUnits.filter(u => u.division || u.dept || u.testerName);
    const syncUnitsEl = $('#ocrExcelSyncUnits');
    const syncUnits = syncUnitsEl ? syncUnitsEl.checked : syncUnitsDocs.length > 0;
    const previewDocs = buildOcrDocsFromExcel(d, mergeMode, dedupExact);
    const existingNameSet = new Set(existingNamedDocs.map(x => String(x.name || '').trim()));
    const conflictingNames = previewDocs.map(x => String(x.name || '').trim()).filter(n => n && existingNameSet.has(n));

    body.innerHTML = `
      <div class="ocr-excel-summary">
        偵測到 <strong>${syncUnitsDocs.length}</strong> 個可對應使用單位、<strong>${activeRows.length}</strong> 筆有效統計列${d.exactDuplicateRowCount > 0 && dedupExact ? `（已排除 ${d.exactDuplicateRowCount} 筆完全重複列）` : ''}、<strong>${d.uniqueDocCount}</strong> 種不重複文件、共 <strong>${d.totalFieldCount}</strong> 個去重後擷取欄位。
      </div>
      ${d.warnings.length ? `
        <div class="notice warn ocr-excel-warnings-box" style="margin-bottom:12px">
          <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:4px">
            <b>匯入檢核明細（共 ${d.warnings.length} 項提醒，請逐項確認）：</b>
          </div>
          <ul class="ocr-excel-warnings-list" style="margin:4px 0 0 18px;padding:0;max-height:185px;overflow-y:auto;font-size:12.5px;line-height:1.55">
            ${d.warnings.map(w => `<li>${esc(w)}</li>`).join('')}
          </ul>
        </div>` : ''}
      <div class="ocr-excel-options">
        ${isExp ? `
          <div class="ocr-excel-opt-group">
            <strong>擴充寫入位置：</strong>
            <label><input type="radio" name="ocrExcelExpTarget" value="new" ${expTarget === 'new' ? 'checked' : ''}> 本次新增文件（套用完整 OCR 規格檢核）</label>
            <label><input type="radio" name="ocrExcelExpTarget" value="previous" ${expTarget === 'previous' ? 'checked' : ''}> ${S.ocr.expansionMode === 'cross_unit' ? '欲共用之已上線文件' : '前次辨識文件'}</label>
          </div>
        ` : ''}
        ${d.exactDuplicateRowCount > 0 ? `
          <div class="ocr-excel-opt-group">
            <strong>重複列處理：</strong>
            <label><input type="checkbox" id="ocrExcelDedupExact" ${dedupExact ? 'checked' : ''}> 自動排除完全重複的統計列（共 ${d.exactDuplicateRowCount} 筆，避免月處理量重複加總）</label>
          </div>
        ` : ''}
        ${hasDupDocNames ? `
          <div class="ocr-excel-opt-group">
            <strong>跨列同名文件處理：</strong>
            <label><input type="radio" name="ocrExcelMergeMode" value="merge" ${mergeMode === 'merge' ? 'checked' : ''}> 依文件名稱合併（加總有效月處理量）</label>
            <label><input type="radio" name="ocrExcelMergeMode" value="split" ${mergeMode === 'split' ? 'checked' : ''}> 依「單位＋文件」拆成獨立項目</label>
          </div>
        ` : ''}
        <div class="ocr-excel-opt-group">
          <strong>寫入方式：</strong>
          <label><input type="radio" name="ocrExcelWriteMode" value="replace" ${writeMode === 'replace' ? 'checked' : ''}> 覆蓋目前清單</label>
          <label><input type="radio" name="ocrExcelWriteMode" value="append" ${writeMode === 'append' ? 'checked' : ''}> 附加到現有清單後方</label>
        </div>
        ${(writeMode === 'append' && conflictingNames.length > 0) ? `
          <div class="ocr-excel-opt-group">
            <strong>與現有畫面同名文件衝突處理（共 ${conflictingNames.length} 種同名）：</strong>
            <label><input type="radio" name="ocrExcelConflictPolicy" value="skip" ${conflictPolicy === 'skip' ? 'checked' : ''}> 略過同名文件（保留畫面現有設定）</label>
            <label><input type="radio" name="ocrExcelConflictPolicy" value="overwrite" ${conflictPolicy === 'overwrite' ? 'checked' : ''}> 以匯入資料覆蓋現有同名文件</label>
            <label><input type="radio" name="ocrExcelConflictPolicy" value="keep_both" ${conflictPolicy === 'keep_both' ? 'checked' : ''}> 仍另建獨立卡片</label>
          </div>
        ` : ''}
        ${syncUnitsDocs.length > 0 ? `
          <div class="ocr-excel-opt-group" style="flex-direction:column;align-items:flex-start;gap:6px">
            <div>
              <strong>跨單位基本資料同步：</strong>
              <label><input type="checkbox" id="ocrExcelSyncUnits" ${syncUnits ? 'checked' : ''}> 同步將 ${syncUnitsDocs.length} 個使用單位寫入「專案基本資料（跨單位使用）」</label>
            </div>
            <div style="font-size:12px;color:#475569;background:#f8fafc;border:1px solid #e2e8f0;border-radius:6px;padding:6px 10px;width:100%">
              對應預覽（總處 ／ 處部 ／ 預計驗測人員類別）：
              ${syncUnitsDocs.slice(0, 5).map(u => `<span style="display:inline-block;margin-right:10px">• ${esc(u.division || '（待補選總處）')} ／ <b>${esc(u.dept || '（待填處部）')}</b> ／ ${esc(u.testerName || '（待填人員類別）')}${u._legacyContactName ? `<span style="color:#64748b">［原表窗口參考：${esc(u._legacyContactName)}］</span>` : ''}</span>`).join('')}
              ${syncUnitsDocs.length > 5 ? `<span>…等共 ${syncUnitsDocs.length} 組</span>` : ''}
            </div>
          </div>
        ` : ''}
      </div>
      <div class="ocr-excel-preview-wrap" tabindex="0" role="region" aria-label="匯入文件預覽表格">
        <table class="ocr-excel-preview-table">
          <thead>
            <tr>
              <th>#</th>
              <th>文件名稱</th>
              <th>OCR</th>
              <th>月處理量</th>
              <th>印刷/清晰/複雜度</th>
              <th>單面頁數/單價</th>
              <th>預計秒數</th>
              <th>擷取欄位數</th>
            </tr>
          </thead>
          <tbody>
            ${previewDocs.slice(0, 100).map((doc, idx) => `
              <tr>
                <td>${idx + 1}</td>
                <th scope="row"><strong>${esc(doc.name)}</strong></th>
                <td>${esc(doc.isOcr || '⚠待選')}</td>
                <td>${doc.volume ? `${fmtN(doc.volume, 0)} 份` : (doc.isOcr === '是' ? '<span style="color:#b91c1c">⚠待補整數</span>' : '—')}</td>
                <td>${[doc.printed || '—', doc.clear || '—', doc.complexity || '—'].join(' / ')}</td>
                <td>${doc.avgPages ? `${doc.avgPages}頁` : '—'} / ${doc.unitCostPerPage ? `$${doc.unitCostPerPage}` : '—'}</td>
                <td>${String(doc.expectedSeconds ?? '').trim() !== '' ? `${esc(doc.expectedSeconds)}秒` : '—'}</td>
                <td>${doc.targetFields.filter(f => f.name).length} 個</td>
              </tr>
            `).join('')}
            ${previewDocs.length > 100 ? `<tr><td colspan="8" style="text-align:center;color:#64748b">…預覽僅顯示前 100 筆，確認寫入時將完整匯入全部 ${previewDocs.length} 種文件…</td></tr>` : ''}
          </tbody>
        </table>
      </div>
      <div class="modal-actions">
        <button class="btn btn-ghost" data-ocr-excel-close type="button">取消</button>
        <button class="btn btn-primary" id="btnConfirmOcrExcel" type="button" autofocus>確認寫入 ${previewDocs.length} 種文件</button>
      </div>
    `;

    $$('input[name="ocrExcelExpTarget"], input[name="ocrExcelMergeMode"], input[name="ocrExcelWriteMode"], input[name="ocrExcelConflictPolicy"], #ocrExcelDedupExact', body).forEach(r => {
      r.addEventListener('change', renderOcrExcelModalBody);
    });
    $('#btnConfirmOcrExcel', body)?.addEventListener('click', () => {
      const doDedup = $('#ocrExcelDedupExact') ? $('#ocrExcelDedupExact').checked : true;
      const mMode = ($('input[name="ocrExcelMergeMode"]:checked')?.value) || 'merge';
      const wMode = ($('input[name="ocrExcelWriteMode"]:checked')?.value) || 'replace';
      const cPolicy = ($('input[name="ocrExcelConflictPolicy"]:checked')?.value) || 'skip';
      const eTarget = ($('input[name="ocrExcelExpTarget"]:checked')?.value) || 'new';
      const doSyncUnits = $('#ocrExcelSyncUnits')?.checked ?? false;
      let countWritten = 0;
      let conflictMsg = '';

      if (S.ocr.isExpansion === '是') {
        const expDocs = buildExpansionDocsFromExcel(pendingOcrExcelData, mMode, eTarget, doDedup);
        const key = eTarget === 'previous' ? 'previousDocuments' : 'newDocuments';
        if (wMode === 'replace') {
          S.ocr[key] = expDocs;
          countWritten = expDocs.length;
        } else {
          const existing = (S.ocr[key] || []).filter(x => String(x.name || '').trim());
          if (cPolicy === 'keep_both') {
            S.ocr[key] = [...existing, ...expDocs];
            countWritten = expDocs.length;
          } else {
            const merged = mergeDocListWithConflictPolicy(existing, expDocs, cPolicy);
            S.ocr[key] = merged.result;
            countWritten = merged.added + merged.overwritten;
            if (merged.skipped) conflictMsg = `（已略過 ${merged.skipped} 種現有同名文件）`;
          }
        }
        if (key === 'previousDocuments' && !S.ocr.previousDocuments.length) {
          S.ocr.previousDocuments = [blankExpansionDoc()];
        }
      } else {
        const finalDocs = buildOcrDocsFromExcel(pendingOcrExcelData, mMode, doDedup);
        if (finalDocs.length === 1) finalDocs[0]._collapsed = false;
        if (wMode === 'replace') {
          S.ocr.docs = finalDocs;
          countWritten = finalDocs.length;
        } else {
          const existingNonBlank = S.ocr.docs.filter(x => String(x.name || '').trim() || x.volume);
          existingNonBlank.forEach(x => { x._collapsed = true; });
          if (cPolicy === 'keep_both') {
            S.ocr.docs = [...existingNonBlank, ...finalDocs];
            countWritten = finalDocs.length;
          } else {
            const merged = mergeDocListWithConflictPolicy(existingNonBlank, finalDocs, cPolicy);
            S.ocr.docs = merged.result.length ? merged.result : [blankDoc()];
            countWritten = merged.added + merged.overwritten;
            if (merged.skipped) conflictMsg = `（已略過 ${merged.skipped} 種現有同名文件）`;
          }
        }
        S.ocr.flowGroups = [];
      }

      const validSyncUnits = (pendingOcrExcelData.uniqueUnits || []).filter(u => u.division || u.dept || u.testerName);
      if (doSyncUnits && validSyncUnits.length > 0) {
        S.form.useSameUnit = 'no';
        S.form.useUnits = validSyncUnits.map(u => ({
          division: u.division || '',
          dept: u.dept || '',
          testerName: u.testerName || ''
        }));
        S.form.useDivision = S.form.useUnits[0].division || '';
        S.form.useDept = S.form.useUnits[0].dept || '';
        S.form.useTesterName = S.form.useUnits[0].testerName || '';
      }
      save();
      $('#ocrExcelModal')?.close();
      pendingOcrExcelData = null;
      render();
      toast(`已成功寫入 ${countWritten} 種辨識文件${conflictMsg}${doSyncUnits && validSyncUnits.length ? `，並同步 ${validSyncUnits.length} 個使用單位` : ''}`);
    });
  }

  function showOcrExcelErrorModal(fileName, errMessage) {
    const modal = $('#ocrExcelModal');
    const body = $('#ocrExcelModalBody');
    if (!modal || !body) {
      toast(errMessage);
      return;
    }
    body.innerHTML = `
      <div class="notice bad" style="margin-bottom:14px">
        <div style="font-weight:700;margin-bottom:6px">✕ Excel 檔案無法匯入：${esc(fileName || '未命名檔案')}</div>
        <div style="line-height:1.6">${esc(errMessage)}</div>
      </div>
      <div style="font-size:13px;color:#475569;line-height:1.6;margin-bottom:14px">
        <strong>常見排除方式：</strong>
        <ul style="margin:4px 0 0 18px;padding:0">
          <li>請確認上傳的是頁面上提供的最新 <b>.xlsx</b> 標準範本（不支援 .csv、.xls 或更名之純文字檔）。</li>
          <li>請勿刪除「01_單位與文件統計」第 1 列的必填表頭（「文件名稱」、「是否為文字/欄位辨識(OCR)」）。</li>
          <li>確認第 3 列起至少填寫 1 筆有效的文件資料。</li>
        </ul>
      </div>
      <div class="modal-actions">
        <a class="btn btn-secondary" href="OCR批次匯入範本.xlsx" download="OCR批次匯入範本.xlsx">⬇ 下載最新標準範本</a>
        <button class="btn btn-primary" data-ocr-excel-close type="button" autofocus>我知道了</button>
      </div>
    `;
    if (typeof modal.showModal === 'function' && !modal.open) modal.showModal();
  }

  async function handleOcrExcelFile(file) {
    if (!file) return;
    try {
      const fName = String(file.name || '').trim();
      if (file.size === 0) {
        throw new Error('您選擇的檔案內容為空白（0 Byte），請確認檔案內容後重新上傳。');
      }
      if (file.size > 20 * 1024 * 1024) {
        throw new Error('Excel 檔案超過 20 MB 上限，請確認是否選錯檔案或先精簡非必要分頁後再上傳。');
      }
      if (/\.csv$/i.test(fName)) {
        throw new Error('目前僅支援標準 Excel 活頁簿（.xlsx），不支援 .csv 逗號分隔檔；請下載標準 Excel 範本填寫後再上傳。');
      }
      if (/\.xls$/i.test(fName)) {
        throw new Error('目前僅支援新版 Excel 活頁簿（.xlsx），請在 Excel 將檔案另存為「.xlsx」格式後再上傳。');
      }
      if (!/\.xlsx$/i.test(fName)) {
        throw new Error(`不支援的檔案格式（${fName}），請選擇 .xlsx 格式的 Excel 範本檔案。`);
      }
      const buf = await file.arrayBuffer();
      const sheets = await parseOcrExcelWorkbook(buf);
      pendingOcrExcelData = extractOcrExcelData(sheets);
      const modal = $('#ocrExcelModal');
      if (modal) {
        renderOcrExcelModalBody();
        if (typeof modal.showModal === 'function' && !modal.open) modal.showModal();
      }
    } catch (err) {
      const rawMsg = String(err?.message || '');
      const friendlyMsg = /[\u4e00-\u9fff]/.test(rawMsg)
        ? rawMsg
        : '無法讀取此 Excel 檔案（檔案可能損毀或並非標準 .xlsx 格式），請重新下載標準範本填寫後再上傳。';
      showOcrExcelErrorModal(file?.name || '', friendlyMsg);
      toast(friendlyMsg);
    }
  }

    function clearPendingOcrExcelData() {
      pendingOcrExcelData = null;
    }
    return {
      handleOcrExcelFile,
      clearPendingOcrExcelData
    };
  };
})(window);
