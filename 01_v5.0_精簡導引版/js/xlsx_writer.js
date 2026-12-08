/*
 * 共用純前端 Excel (.xlsx) 產生器（依賴既有 jszip.min.js，免外部套件）
 * 供「送案完整包 OCR 附表」與「營運工具 admin.html 離線提案彙整總表」共用
 */
(function () {
  function xmlEsc(s) {
    return String(s == null ? '' : s)
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function colName(idx) {
    let res = '';
    let v = idx;
    do {
      res = String.fromCharCode(65 + (v % 26)) + res;
      v = Math.floor(v / 26) - 1;
    } while (v >= 0);
    return res;
  }

  function safeSheetName(name, fallbackIndex) {
    const cleaned = String(name || `Sheet${fallbackIndex}`)
      .replace(/[\\/?*[\]:]/g, '_')
      .trim()
      .slice(0, 31);
    return cleaned || `Sheet${fallbackIndex}`;
  }

  function buildCellXml(col, rowIdx, val, styleIdx) {
    const ref = `${col}${rowIdx}`;
    const sAttr = styleIdx ? ` s="${styleIdx}"` : '';
    if (typeof val === 'number' && Number.isFinite(val)) {
      return `<c r="${ref}"${sAttr} t="n"><v>${val}</v></c>`;
    }
    return `<c r="${ref}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(val)}</t></is></c>`;
  }

  function buildSheetXml(sheet) {
    const headers = Array.isArray(sheet.headers) ? sheet.headers : [];
    const rows = Array.isArray(sheet.rows) ? sheet.rows : [];
    const colCount = Math.max(headers.length, ...rows.map(r => (Array.isArray(r) ? r.length : 0)), 1);
    const widths = Array.isArray(sheet.colWidths) ? sheet.colWidths : [];

    const colsXml = Array.from({ length: colCount }, (_, i) => {
      const w = widths[i] || 18;
      return `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`;
    }).join('');

    const allRows = headers.length ? [headers, ...rows] : rows;
    const rowsXml = allRows.map((row, rIdx) => {
      const rowNum = rIdx + 1;
      const isHeader = headers.length > 0 && rIdx === 0;
      const cells = Array.from({ length: colCount }, (_, cIdx) => {
        const val = Array.isArray(row) ? row[cIdx] : '';
        return buildCellXml(colName(cIdx), rowNum, val == null ? '' : val, isHeader ? 1 : 2);
      }).join('');
      return `<row r="${rowNum}"${isHeader ? ' ht="24" customHeight="1"' : ''}>${cells}</row>`;
    }).join('');

    const freezeXml = headers.length
      ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
      : '';
    const autoFilterXml = headers.length && allRows.length >= 1
      ? `<autoFilter ref="A1:${colName(colCount - 1)}${allRows.length}"/>`
      : '';

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
      + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`
      + freezeXml
      + `<cols>${colsXml}</cols>`
      + `<sheetData>${rowsXml}</sheetData>`
      + autoFilterXml
      + `</worksheet>`;
  }

  async function buildWorkbookBlob(sheets, meta = {}) {
    if (typeof window.JSZip !== 'function') {
      throw new Error('缺少 JSZip 元件，無法產生 Excel 檔案');
    }
    const list = (Array.isArray(sheets) && sheets.length) ? sheets : [{ name: 'Sheet1', headers: ['資料'], rows: [] }];
    const zip = new JSZip();
    const now = new Date().toISOString();
    const usedNames = new Set();

    const normalized = list.map((s, idx) => {
      let nm = safeSheetName(s.name, idx + 1);
      while (usedNames.has(nm)) {
        nm = safeSheetName(`${nm.slice(0, 28)}_${idx + 1}`, idx + 1);
      }
      usedNames.add(nm);
      return { ...s, safeName: nm, id: idx + 1 };
    });

    const sheetOverrides = normalized.map(s =>
      `<Override PartName="/xl/worksheets/sheet${s.id}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    ).join('');

    zip.file('[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
      + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
      + `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
      + `<Default Extension="xml" ContentType="application/xml"/>`
      + `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>`
      + sheetOverrides
      + `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>`
      + `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>`
      + `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>`
      + `</Types>`
    );

    zip.file('_rels/.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
      + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
      + `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>`
      + `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>`
      + `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>`
      + `</Relationships>`
    );

    const wbSheetsXml = normalized.map(s =>
      `<sheet name="${xmlEsc(s.safeName)}" sheetId="${s.id}" r:id="rId${s.id}"/>`
    ).join('');
    zip.file('xl/workbook.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
      + `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
      + `<sheets>${wbSheetsXml}</sheets></workbook>`
    );

    const wbRelsXml = normalized.map(s =>
      `<Relationship Id="rId${s.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${s.id}.xml"/>`
    ).join('') + `<Relationship Id="rId${normalized.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`;
    zip.file('xl/_rels/workbook.xml.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
      + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wbRelsXml}</Relationships>`
    );

    normalized.forEach(s => {
      zip.file(`xl/worksheets/sheet${s.id}.xml`, buildSheetXml(s));
    });

    zip.file('xl/styles.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
      + `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`
      + `<fonts count="2">`
      + `<font><sz val="10"/><name val="Microsoft JhengHei"/></font>`
      + `<font><b/><color rgb="FFFFFFFF"/><sz val="10"/><name val="Microsoft JhengHei"/></font>`
      + `</fonts>`
      + `<fills count="3">`
      + `<fill><patternFill patternType="none"/></fill>`
      + `<fill><patternFill patternType="gray125"/></fill>`
      + `<fill><patternFill patternType="solid"><fgColor rgb="FF1A1A1A"/><bgColor indexed="64"/></patternFill></fill>`
      + `</fills>`
      + `<borders count="2">`
      + `<border><left/><right/><top/><bottom/><diagonal/></border>`
      + `<border><left style="thin"><color rgb="FFD9D9D9"/></left><right style="thin"><color rgb="FFD9D9D9"/></right><top style="thin"><color rgb="FFD9D9D9"/></top><bottom style="thin"><color rgb="FFD9D9D9"/></bottom><diagonal/></border>`
      + `</borders>`
      + `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`
      + `<cellXfs count="3">`
      + `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>`
      + `<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>`
      + `<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>`
      + `</cellXfs>`
      + `</styleSheet>`
    );

    const title = xmlEsc(meta.title || 'AI專案提案導引 匯出報表');
    zip.file('docProps/core.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
      + `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">`
      + `<dc:title>${title}</dc:title><dc:creator>AI專案提案導引</dc:creator>`
      + `<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created>`
      + `<dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>`
      + `</cp:coreProperties>`
    );
    zip.file('docProps/app.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
      + `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">`
      + `<Application>AI專案提案導引</Application></Properties>`
    );

    return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  function downloadBlob(blob, filename) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 2500);
  }

  window.FAPGT_XLSX = { buildWorkbookBlob, downloadBlob };
})();
