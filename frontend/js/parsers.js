/* =====================================================================
 * 잉뷰어 (ING Viewer) — 문서 파서 모음
 *  - 엑셀(.xlsx/.xls/.csv) : SheetJS
 *  - 워드(.docx)           : Mammoth.js
 *  - 한글(.hwpx)           : JSZip + XML(OWPML) 직접 파서
 *  - 파워포인트(.pptx)      : JSZip + XML(OOXML) 직접 파서
 * 모든 처리는 브라우저 안에서만 실행되며 서버로 파일을 보내지 않습니다.
 * ===================================================================== */
(function (global) {
  'use strict';

  const EXCEL_MAX_ROWS = 1000;
  const EXCEL_MAX_COLS = 60;
  const HWPX_MAX_TABLE_ROWS = 300;

  /* ---------- 공통 유틸 ---------- */
  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }
  function escAttr(s) { return esc(s).replace(/\n/g, ' &#10; '); }

  function parseXml(text, label) {
    const doc = new DOMParser().parseFromString(text, 'application/xml');
    const err = doc.getElementsByTagName('parsererror');
    if (err && err.length) {
      throw new Error((label || 'XML') + ' 문서를 해석하지 못했습니다.');
    }
    return doc;
  }
  function allByLocal(root, name) {
    const out = [];
    const list = root.getElementsByTagName('*');
    for (let i = 0; i < list.length; i++) {
      if (list[i].localName === name) out.push(list[i]);
    }
    return out;
  }
  function childrenByLocal(node, name) {
    const out = [];
    if (!node) return out;
    for (let i = 0; i < node.children.length; i++) {
      if (node.children[i].localName === name) out.push(node.children[i]);
    }
    return out;
  }
  function firstChild(node, name) {
    if (!node) return null;
    for (let i = 0; i < node.children.length; i++) {
      if (node.children[i].localName === name) return node.children[i];
    }
    return null;
  }
  function firstDesc(node, name) {
    if (!node) return null;
    const list = node.getElementsByTagName('*');
    for (let i = 0; i < list.length; i++) {
      if (list[i].localName === name) return list[i];
    }
    return null;
  }
  function num(v, d) {
    const n = parseFloat(v);
    return isFinite(n) ? n : (d == null ? 0 : d);
  }
  function clamp(v, a, b) { return Math.max(a, Math.min(b, v)); }

  /* ---------- ZIP 경로 도우미 ---------- */
  function resolveZipPath(zip, path) {
    if (!path) return null;
    const clean = String(path).replace(/\\/g, '/').replace(/^\.?\//, '').replace(/^\/+/, '');
    if (zip.file(clean)) return clean;
    const lower = clean.toLowerCase();
    const keys = Object.keys(zip.files);
    for (const k of keys) {
      if (k.toLowerCase() === lower) return k;
    }
    for (const k of keys) {
      if (k.toLowerCase().endsWith('/' + lower)) return k;
    }
    return null;
  }
  async function readZipText(zip, path) {
    const k = resolveZipPath(zip, path);
    if (!k) return null;
    return await zip.file(k).async('string');
  }
  async function readZipBase64(zip, path) {
    const k = resolveZipPath(zip, path);
    if (!k) return null;
    return await zip.file(k).async('base64');
  }

  /* =====================================================================
   * 1) 엑셀 (xlsx / xls / csv) — SheetJS
   * ===================================================================== */
  function decodeTextBuffer(buf) {
    const bytes = new Uint8Array(buf);
    if (bytes.length >= 3 && bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF) {
      return new TextDecoder('utf-8').decode(bytes.subarray(3));
    }
    if (bytes.length >= 2 && bytes[0] === 0xFF && bytes[1] === 0xFE) {
      return new TextDecoder('utf-16le').decode(bytes.subarray(2));
    }
    if (bytes.length >= 2 && bytes[0] === 0xFE && bytes[1] === 0xFF) {
      return new TextDecoder('utf-16be').decode(bytes.subarray(2));
    }
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    } catch (e) {
      // 한국에서 흔한 EUC-KR(CP949) CSV
      try { return new TextDecoder('euc-kr').decode(bytes); }
      catch (e2) { return new TextDecoder('utf-8').decode(bytes); }
    }
  }

  function parseWorkbook(arrayBuffer, fileName, ext, XLSX) {
    if (!XLSX) throw new Error('엑셀 해석 라이브러리를 찾을 수 없습니다.');
    const kind = (ext || '').toLowerCase();
    let wb;
    if (kind === 'csv') {
      const text = decodeTextBuffer(arrayBuffer);
      wb = XLSX.read(text, { type: 'string', raw: false, cellDates: true });
    } else {
      wb = XLSX.read(new Uint8Array(arrayBuffer), { type: 'array', cellDates: true });
    }
    const sheetNames = (wb.SheetNames || []).filter(function (n) { return wb.Sheets && wb.Sheets[n]; });
    if (!sheetNames.length) throw new Error('시트를 찾을 수 없습니다.');

    const pages = sheetNames.map(function (name) {
      const ws = wb.Sheets[name];
      let html = '';
      let truncated = null;
      if (!ws || !ws['!ref']) {
        html = '<div class="doc-empty-sheet">이 시트에는 표시할 내용이 없습니다.</div>';
      } else {
        const res = renderSheet(ws, name, XLSX);
        html = res.html;
        truncated = res.truncated;
      }
      return { title: name, html: html, notice: truncated };
    });

    return {
      type: 'excel',
      sheetNames: sheetNames,
      pages: pages
    };
  }

  function renderSheet(ws, sheetName, XLSX) {
    const range = XLSX.utils.decode_range(ws['!ref']);
    const totalRows = range.e.r - range.s.r + 1;
    const totalCols = range.e.c - range.s.c + 1;
    const rowCount = Math.min(totalRows, EXCEL_MAX_ROWS);
    const colCount = Math.min(totalCols, EXCEL_MAX_COLS);
    const endR = range.s.r + rowCount - 1;
    const endC = range.s.c + colCount - 1;
    const truncated = (rowCount < totalRows || colCount < totalCols)
      ? { rows: totalRows, cols: totalCols, shownRows: rowCount, shownCols: colCount }
      : null;

    const aoa = XLSX.utils.sheet_to_json(ws, {
      header: 1, raw: false, defval: '', blankrows: true,
      range: { s: { r: range.s.r, c: range.s.c }, e: { r: endR, c: endC } }
    });

    // 마지막 빈 행 정리
    let lastRow = aoa.length - 1;
    while (lastRow > 0 && aoa[lastRow].every(function (v) { return v === '' || v == null; })) lastRow--;
    const rows = aoa.slice(0, lastRow + 1);

    // 병합 셀 맵
    const mergeStart = {}; // "r_c" -> {rowspan, colspan}
    const mergeCovered = {}; // "r_c" -> true
    (ws['!merges'] || []).forEach(function (m) {
      const r0 = m.s.r - range.s.r, c0 = m.s.c - range.s.c;
      const r1 = Math.min(m.e.r - range.s.r, rowCount - 1);
      const c1 = Math.min(m.e.c - range.s.c, colCount - 1);
      if (r0 < 0 || c0 < 0 || r0 >= rowCount || c0 >= colCount) return;
      const rs = r1 - r0 + 1, cs = c1 - c0 + 1;
      if (rs < 1 || cs < 1) return;
      if (rs === 1 && cs === 1) return;
      mergeStart[r0 + '_' + c0] = { rowspan: rs, colspan: cs };
      for (let r = r0; r <= r1; r++) {
        for (let c = c0; c <= c1; c++) {
          if (r === r0 && c === c0) continue;
          mergeCovered[r + '_' + c] = true;
        }
      }
    });

    // 셀 타입 확인 (숫자 정렬용)
    function cellInfo(r, c) {
      const addr = XLSX.utils.encode_cell({ r: range.s.r + r, c: range.s.c + c });
      return ws[addr] || null;
    }

    // 헤더 행 판단: 앞쪽 10행 안에서 '문자 셀만 2개 이상 + 뒤에 데이터 행이 있는' 첫 행
    let headerRow = -1;
    const scanMax = Math.min(rows.length - 1, 10);
    for (let r = 0; r < scanMax; r++) {
      const row = rows[r] || [];
      let nonEmpty = 0, hasNum = false;
      for (let c = 0; c < colCount; c++) {
        if (mergeCovered[r + '_' + c]) continue;
        const v = row[c];
        if (v === '' || v == null) continue;
        nonEmpty++;
        const cell = cellInfo(r, c);
        if (cell && cell.t === 'n') hasNum = true;
      }
      if (nonEmpty >= 2 && !hasNum) {
        let next = r + 1;
        while (next < rows.length && !(rows[next] || []).some(function (v) { return v !== '' && v != null; })) next++;
        if (next < rows.length) { headerRow = r; break; }
      }
    }

    // 열 너비
    let colgroup = '';
    const colsInfo = ws['!cols'] || [];
    let hasColWidth = false;
    const colPx = [];
    for (let c = 0; c < colCount; c++) {
      const ci = colsInfo[range.s.c + c];
      let w = 0;
      if (ci) {
        if (ci.wpx) w = ci.wpx;
        else if (ci.wch) w = Math.round(ci.wch * 8 + 10);
        else if (ci.width) w = Math.round(ci.width * 8 + 10);
      }
      if (w > 0) { hasColWidth = true; colPx.push(clamp(Math.round(w), 48, 420)); }
      else colPx.push(0);
    }
    if (hasColWidth) {
      colgroup = '<colgroup>' + colPx.map(function (w) {
        return w ? '<col style="width:' + w + 'px">' : '<col>';
      }).join('') + '</colgroup>';
    }

    function rowHtml(r, isHead) {
      const row = rows[r] || [];
      let out = '<tr>';
      for (let c = 0; c < colCount; c++) {
        if (mergeCovered[r + '_' + c]) continue;
        const span = mergeStart[r + '_' + c];
        let val = row[c];
        if (val == null) val = '';
        val = String(val);
        const cell = cellInfo(r, c);
        let cls = '';
        if (cell && cell.t === 'n' && !isHead) cls = 'num';
        else if (cell && cell.t === 'b') cls = 'center';
        else if (cell && cell.t === 'e') cls = 'err';
        const attrs = (span ? (span.rowspan > 1 ? ' rowspan="' + span.rowspan + '"' : '') + (span.colspan > 1 ? ' colspan="' + span.colspan + '"' : '') : '')
          + (cls ? ' class="' + cls + '"' : '');
        const content = val === '' ? '&nbsp;' : esc(val).replace(/\r?\n/g, '<br>');
        out += isHead ? ('<th' + attrs + '>' + content + '</th>') : ('<td' + attrs + '>' + content + '</td>');
      }
      return out + '</tr>';
    }

    let body = '<tbody>';
    for (let r = 0; r < rows.length; r++) {
      body += rowHtml(r, r === headerRow);
    }
    body += '</tbody>';

    const notice = truncated
      ? '<div class="doc-trunc-note">⚠ 표가 커서 앞부분 ' + truncated.shownRows.toLocaleString('ko-KR') + '행 × ' + truncated.shownCols + '열만 표시합니다. (전체 ' + truncated.rows.toLocaleString('ko-KR') + '행 × ' + truncated.cols + '열)</div>'
      : '';

    const html = ''
      + '<div class="excel-head">'
      + '  <span class="doc-badge">📊 엑셀 시트</span>'
      + '  <span class="excel-sheet-label">' + esc(sheetName) + '</span>'
      + '</div>'
      + notice
      + '<div class="excel-wrap"><table class="excel-table">' + colgroup + body + '</table></div>';

    return { html: html, truncated: truncated };
  }

  /* =====================================================================
   * 2) 워드 (docx) — Mammoth.js
   * ===================================================================== */
  async function parseDocx(arrayBuffer, mammothLib) {
    if (!mammothLib) throw new Error('워드 해석 라이브러리를 찾을 수 없습니다.');
    const styleMap = [
      "p[style-name='Title'] => h1.doc-word-title:fresh",
      "p[style-name='제목'] => h1.doc-word-title:fresh",
      "p[style-name='제목 1'] => h1:fresh",
      "p[style-name='제목 2'] => h2:fresh",
      "p[style-name='제목 3'] => h3:fresh",
      "table => table.doc-table"
    ];
    const options = {
      styleMap: styleMap,
      convertImage: mammothLib.images.imgElement(function (image) {
        return image.read('base64').then(function (b64) {
          return { src: 'data:' + (image.contentType || 'image/png') + ';base64,' + b64 };
        });
      })
    };
    const result = await mammothLib.convertToHtml({ arrayBuffer: arrayBuffer }, options);
    let html = result.value || '';
    if (!html.trim()) {
      html = '<p class="doc-empty-sheet">문서에 표시할 내용이 없습니다.</p>';
    }
    return { html: html, messages: result.messages || [] };
  }

  /* =====================================================================
   * 3) 한글 (hwpx) — JSZip + OWPML XML 파서
   * ===================================================================== */
  function parseHwpxColors(headerDoc) {
    const charProps = {};
    const paraProps = {};
    if (!headerDoc) return { charProps: charProps, paraProps: paraProps };

    allByLocal(headerDoc, 'charPr').forEach(function (el) {
      const id = el.getAttribute('id');
      if (id == null) return;
      const height = num(el.getAttribute('height'), 1000);
      let color = el.getAttribute('textColor') || '#000000';
      if (!/^#[0-9a-fA-F]{6}$/.test(color)) color = '#000000';
      const boldEl = firstDesc(el, 'bold');
      const italicEl = firstDesc(el, 'italic');
      let bold = !!boldEl;
      let italic = !!italicEl;
      // 일부 생성기는 bold/italic 을 속성으로 기록하기도 함
      if (!bold && el.getAttribute('bold') === '1') bold = true;
      if (!italic && el.getAttribute('italic') === '1') italic = true;
      let shade = el.getAttribute('shadeColor') || 'none';
      if (!/^#[0-9a-fA-F]{6}$/.test(shade)) shade = '';
      charProps[id] = {
        pt: clamp(height / 100, 5, 72),
        color: color,
        shade: shade,
        bold: bold,
        italic: italic
      };
    });

    allByLocal(headerDoc, 'paraPr').forEach(function (el) {
      const id = el.getAttribute('id');
      if (id == null) return;
      const alignEl = firstDesc(el, 'align');
      let horizontal = alignEl ? (alignEl.getAttribute('horizontal') || '') : '';
      const lsEl = firstDesc(el, 'lineSpacing');
      let lineHeight = 1.65;
      if (lsEl) {
        const type = lsEl.getAttribute('type') || 'PERCENT';
        const v = num(lsEl.getAttribute('value'), 0);
        if (type === 'PERCENT' && v > 0) lineHeight = clamp(v / 100, 1.0, 3.2);
      }
      paraProps[id] = { align: horizontal, lineHeight: lineHeight };
    });
    return { charProps: charProps, paraProps: paraProps };
  }

  async function parseHwpx(arrayBuffer, JSZip) {
    if (!JSZip) throw new Error('한글 문서 해석 라이브러리를 찾을 수 없습니다.');
    const zip = await JSZip.loadAsync(arrayBuffer);

    // 섹션 목록 (Contents/section0.xml, section1.xml ...)
    const allKeys = Object.keys(zip.files);
    let sectionKeys = allKeys.filter(function (k) { return /(^|\/)Contents\/section\d+\.xml$/i.test(k); });
    if (!sectionKeys.length) sectionKeys = allKeys.filter(function (k) { return /(^|\/)section\d+\.xml$/i.test(k); });
    sectionKeys.sort(function (a, b) {
      const na = parseInt((a.match(/section(\d+)\.xml$/i) || [])[1] || '0', 10);
      const nb = parseInt((b.match(/section(\d+)\.xml$/i) || [])[1] || '0', 10);
      return na - nb;
    });
    if (!sectionKeys.length) throw new Error('한글(.hwpx) 문서 본문(section)을 찾을 수 없습니다.');

    // 스타일 정의
    let headerDoc = null;
    const headerKey = resolveZipPath(zip, 'Contents/header.xml');
    if (headerKey) {
      try { headerDoc = parseXml(await zip.file(headerKey).async('string'), 'header.xml'); } catch (e) { headerDoc = null; }
    }
    const styles = parseHwpxColors(headerDoc);

    // 이미지(manifest) 매핑
    const manifest = {};
    const hpfKey = resolveZipPath(zip, 'Contents/content.hpf');
    if (hpfKey) {
      try {
        const hpfDoc = parseXml(await zip.file(hpfKey).async('string'), 'content.hpf');
        allByLocal(hpfDoc, 'item').forEach(function (it) {
          const id = it.getAttribute('id'), href = it.getAttribute('href');
          if (id && href) manifest[id] = { href: href, media: it.getAttribute('media-type') || '' };
        });
      } catch (e) { /* manifest 없어도 본문 파싱은 계속 */ }
    }
    const images = {};
    for (const id of Object.keys(manifest)) {
      const info = manifest[id];
      let b64 = await readZipBase64(zip, info.href);
      if (!b64) b64 = await readZipBase64(zip, 'Contents/' + info.href);
      if (b64) {
        const media = info.media || guessImageMime(info.href);
        images[id] = 'data:' + media + ';base64,' + b64;
      }
    }

    const pages = [];
    for (const key of sectionKeys) {
      const xmlText = await zip.file(key).async('string');
      const doc = parseXml(xmlText, 'section');
      const sec = doc.documentElement;
      let html = '';
      const blocks = Array.from(sec.children).filter(function (n) { return n.localName === 'p' || n.localName === 'tbl'; });
      for (const blk of blocks) {
        if (blk.localName === 'tbl') html += hwpxTableHtml(blk, styles, images, 1);
        else html += hwpxParagraphHtml(blk, styles, images, 0);
      }
      if (!html.trim()) html = '<p class="doc-empty-sheet">이 페이지에는 표시할 내용이 없습니다.</p>';
      pages.push({ html: html });
    }
    return { pages: pages };
  }

  function guessImageMime(href) {
    const ext = (String(href).split('.').pop() || '').toLowerCase();
    if (ext === 'jpg' || ext === 'jpeg') return 'image/jpeg';
    if (ext === 'gif') return 'image/gif';
    if (ext === 'bmp') return 'image/bmp';
    if (ext === 'webp') return 'image/webp';
    if (ext === 'svg') return 'image/svg+xml';
    return 'image/png';
  }

  function hwpxCharStyle(charPrId, styles) {
    const cp = styles.charProps[charPrId] || styles.charProps['0'] || { pt: 10, color: '#000000', bold: false, italic: false };
    return 'font-size:' + (cp.pt * 1.3333).toFixed(1) + 'px;' + (cp.color && cp.color !== '#000000' ? 'color:' + cp.color + ';' : '')
      + (cp.shade ? 'background-color:' + cp.shade + ';' : '')
      + (cp.bold ? 'font-weight:700;' : '') + (cp.italic ? 'font-style:italic;' : '');
  }

  function hwpxRunsHtml(run, styles, images, depth) {
    const charId = run.getAttribute('charPrIDRef');
    const st = hwpxCharStyle(charId, styles);
    let inner = '';
    for (let i = 0; i < run.children.length; i++) {
      const node = run.children[i];
      const ln = node.localName;
      if (ln === 't') {
        inner += '<span style="' + st + '">' + esc(node.textContent) + '</span>';
      } else if (ln === 'tab') {
        inner += '<span class="doc-tab-space" style="' + st + '">&#9;</span>';
      } else if (ln === 'lineBreak') {
        inner += '<br>';
      } else if (ln === 'pic') {
        const imgEl = firstDesc(node, 'img');
        const ref = imgEl ? (imgEl.getAttribute('binaryItemIDRef') || imgEl.getAttribute('binItem') || '') : '';
        const src = images[ref];
        if (src) inner += '<img class="doc-img" src="' + src + '" alt="문서 이미지">';
      } else if (ln === 'tbl' && depth < 3) {
        inner += hwpxTableHtml(node, styles, images, depth + 1);
      }
    }
    return inner;
  }

  function hwpxParagraphHtml(p, styles, images, depth) {
    const paraId = p.getAttribute('paraPrIDRef');
    const pp = styles.paraProps[paraId] || { align: 'JUSTIFY', lineHeight: 1.65 };
    let textAlign = 'left';
    const a = (pp.align || '').toUpperCase();
    if (a === 'CENTER') textAlign = 'center';
    else if (a === 'RIGHT') textAlign = 'right';
    else if (a === 'DISTRIBUTE' || a === 'DISTRIBUTE_SPACE') textAlign = 'justify';
    else if (a === 'JUSTIFY') textAlign = 'left';

    let inner = '';
    let hasBlockChild = false;
    let hasText = false;
    let hasVisual = false;
    for (let i = 0; i < p.children.length; i++) {
      const node = p.children[i];
      if (node.localName === 'run') {
        inner += hwpxRunsHtml(node, styles, images, depth);
        const t = node.textContent || '';
        if (t.replace(/\s+/g, '').length) { hasText = true; hasVisual = true; }
        for (let j = 0; j < node.children.length; j++) {
          const cl = node.children[j].localName;
          if (cl === 'tbl') { hasBlockChild = true; hasVisual = true; }
          else if (cl === 'pic' || cl === 'lineBreak' || cl === 'tab') hasVisual = true;
        }
      } else if (node.localName === 'tbl' && depth < 3) {
        inner += hwpxTableHtml(node, styles, images, depth + 1);
        hasBlockChild = true;
        hasVisual = true;
      }
    }
    if (hasBlockChild) {
      return '<div class="doc-p doc-p-block" style="text-align:' + textAlign + ';">' + inner + '</div>';
    }
    if (!hasVisual) {
      // 구역/문단 속성만 담은 문단(secPr, ctrl 등)은 빈 줄로 그리지 않음
      if (firstDesc(p, 'secPr') || firstDesc(p, 'ctrl')) return '';
      return '<p class="doc-p doc-blank" style="line-height:' + pp.lineHeight + ';"><br></p>';
    }
    return '<p class="doc-p" style="text-align:' + textAlign + ';line-height:' + pp.lineHeight + ';">' + inner + '</p>';
  }

  function hwpxTableHtml(tbl, styles, images, depth) {
    const trs = childrenByLocal(tbl, 'tr');
    if (!trs.length) return '';
    // 그리드에 셀 배치 (cellAddr 우선, 없으면 순서대로)
    const grid = []; // rows of {el, colspan, rowspan, header} | {covered:true}
    function ensureRow(r) { while (grid.length <= r) grid.push([]); }
    trs.slice(0, HWPX_MAX_TABLE_ROWS).forEach(function (tr, rIdx) {
      ensureRow(rIdx);
      const tcs = childrenByLocal(tr, 'tc');
      let colCursor = 0;
      // 빈 칸 건너뛰기 위한 헬퍼
      function nextFreeCol(row, start) {
        let c = start;
        while (grid[row][c]) c++;
        return c;
      }
      tcs.forEach(function (tc) {
        const addr = firstChild(tc, 'cellAddr');
        let rowIdx = rIdx, colIdx = colCursor;
        if (addr) {
          const ra = parseInt(addr.getAttribute('rowAddr'), 10);
          const ca = parseInt(addr.getAttribute('colAddr'), 10);
          if (isFinite(ra)) rowIdx = ra;
          if (isFinite(ca)) colIdx = ca;
        }
        ensureRow(rowIdx);
        if (grid[rowIdx][colIdx]) colIdx = nextFreeCol(rowIdx, colIdx);
        const spanEl = firstChild(tc, 'cellSpan');
        let colspan = 1, rowspan = 1;
        if (spanEl) {
          colspan = Math.max(1, parseInt(spanEl.getAttribute('colSpan') || spanEl.getAttribute('colspan') || '1', 10) || 1);
          rowspan = Math.max(1, parseInt(spanEl.getAttribute('rowSpan') || spanEl.getAttribute('rowspan') || '1', 10) || 1);
        } else {
          colspan = Math.max(1, parseInt(tc.getAttribute('colSpan') || tc.getAttribute('colspan') || '1', 10) || 1);
          rowspan = Math.max(1, parseInt(tc.getAttribute('rowSpan') || tc.getAttribute('rowspan') || '1', 10) || 1);
        }
        const isHeader = tc.getAttribute('header') === '1';
        // 셀 내용
        const sub = firstChild(tc, 'subList');
        let cellHtml = '';
        if (sub) {
          childrenByLocal(sub, 'p').forEach(function (cp) {
            cellHtml += hwpxParagraphHtml(cp, styles, images, depth);
          });
        } else {
          childrenByLocal(tc, 'p').forEach(function (cp) {
            cellHtml += hwpxParagraphHtml(cp, styles, images, depth);
          });
        }
        grid[rowIdx][colIdx] = { el: tc, colspan: colspan, rowspan: rowspan, header: isHeader, html: cellHtml };
        for (let rr = rowIdx; rr < rowIdx + rowspan; rr++) {
          ensureRow(rr);
          for (let cc = colIdx; cc < colIdx + colspan; cc++) {
            if (rr === rowIdx && cc === colIdx) continue;
            grid[rr][cc] = { covered: true };
          }
        }
        colCursor = colIdx + colspan;
      });
    });

    let html = '<table class="doc-table hwpx-table"><tbody>';
    grid.forEach(function (row) {
      html += '<tr>';
      (row || []).forEach(function (cell) {
        if (!cell || cell.covered) return;
        const tag = cell.header ? 'th' : 'td';
        const attrs = (cell.colspan > 1 ? ' colspan="' + cell.colspan + '"' : '') + (cell.rowspan > 1 ? ' rowspan="' + cell.rowspan + '"' : '');
        html += '<' + tag + attrs + '>' + cell.html + '</' + tag + '>';
      });
      html += '</tr>';
    });
    html += '</tbody></table>';
    if (trs.length > HWPX_MAX_TABLE_ROWS) {
      html += '<div class="doc-trunc-note">⚠ 표가 커서 앞부분 ' + HWPX_MAX_TABLE_ROWS + '행만 표시합니다.</div>';
    }
    return html;
  }

  /* =====================================================================
   * 4) 파워포인트 (pptx) — JSZip + OOXML 파서
   * ===================================================================== */
  const PRST_COLORS = {
    black: '#000000', white: '#FFFFFF', red: '#FF0000', green: '#008000', blue: '#0000FF',
    yellow: '#FFFF00', gray: '#808080', grey: '#808080', orange: '#FFA500', purple: '#800080'
  };

  function normHex(v) {
    let s = String(v || '').replace('#', '').trim();
    if (s.length === 3) s = s[0] + s[0] + s[1] + s[1] + s[2] + s[2];
    return /^[0-9a-fA-F]{6}$/.test(s) ? s.toUpperCase() : '000000';
  }

  function pptxColorEl(el, scheme) {
    if (!el) return null;
    const ln = el.localName;
    if (ln === 'srgbClr') return '#' + normHex(el.getAttribute('val'));
    if (ln === 'sysClr') return '#' + normHex(el.getAttribute('lastClr') || (el.getAttribute('val') === 'window' ? 'FFFFFF' : '000000'));
    if (ln === 'schemeClr') return schemeColor(el.getAttribute('val'), scheme);
    if (ln === 'prstClr') return PRST_COLORS[String(el.getAttribute('val') || '').toLowerCase()] || '#000000';
    if (ln === 'scrgbClr') {
      const toHex = function (v) { return ('0' + Math.round(clamp(parseFloat(v || '0'), 0, 100) * 2.55).toString(16)).slice(-2); };
      return '#' + (toHex(el.getAttribute('r')) + toHex(el.getAttribute('g')) + toHex(el.getAttribute('b'))).toUpperCase();
    }
    return null;
  }
  function schemeColor(val, scheme) {
    if (!val) return null;
    const alias = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
    const key = alias[val] || val;
    if (scheme && scheme[key]) return scheme[key];
    if (/^[0-9a-fA-F]{6}$/.test(val)) return '#' + val.toUpperCase();
    return null;
  }
  function pptxFirstColor(container, scheme) {
    if (!container) return null;
    for (let i = 0; i < container.children.length; i++) {
      const c = container.children[i];
      const col = pptxColorEl(c, scheme);
      if (col) return col;
    }
    return null;
  }
  // solidFill / gradFill / noFill 등을 판별해 {kind, color|gradient|rId} 반환
  function pptxFillInfo(parent, scheme) {
    if (!parent) return null;
    for (let i = 0; i < parent.children.length; i++) {
      const c = parent.children[i];
      const ln = c.localName;
      if (ln === 'noFill') return { kind: 'none' };
      if (ln === 'solidFill') {
        const col = pptxFirstColor(c, scheme);
        if (col) return { kind: 'solid', color: col };
      }
      if (ln === 'gradFill') {
        const gsList = firstChild(c, 'gsLst');
        const stops = [];
        if (gsList) {
          childrenByLocal(gsList, 'gs').forEach(function (gs) {
            const col = pptxFirstColor(gs, scheme);
            const pos = clamp(num(gs.getAttribute('pos'), 0) / 1000, 0, 100);
            if (col) stops.push({ pos: pos, color: col });
          });
        }
        if (stops.length) {
          stops.sort(function (a, b) { return a.pos - b.pos; });
          const ang = firstChild(c, 'lin');
          const deg = ang ? num(ang.getAttribute('ang'), 0) / 60000 : 90;
          const css = 'linear-gradient(' + (deg + 90).toFixed(0) + 'deg,' + stops.map(function (s) { return s.color + ' ' + s.pos.toFixed(0) + '%'; }).join(',') + ')';
          return { kind: 'gradient', css: css };
        }
      }
      if (ln === 'blipFill') {
        const blip = firstDesc(c, 'blip');
        const rId = blip ? (blip.getAttribute('r:embed') || blip.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed') || blip.getAttribute('embed')) : null;
        if (rId) return { kind: 'image', rId: rId };
      }
      if (ln === 'pattFill') {
        const fg = firstChild(c, 'fgClr');
        const col = pptxFirstColor(fg, scheme);
        if (col) return { kind: 'solid', color: col };
      }
    }
    return null;
  }

  function parseThemeColors(xmlText) {
    const scheme = {};
    if (!xmlText) return scheme;
    try {
      const doc = parseXml(xmlText);
      const cs = firstDesc(doc.documentElement, 'clrScheme');
      if (!cs) return scheme;
      for (let i = 0; i < cs.children.length; i++) {
        const child = cs.children[i];
        const name = child.localName;
        let colEl = null;
        for (let j = 0; j < child.children.length; j++) {
          if (['srgbClr', 'sysClr', 'scrgbClr', 'prstClr'].indexOf(child.children[j].localName) >= 0) { colEl = child.children[j]; break; }
        }
        const col = pptxColorEl(colEl, {});
        if (col) scheme[name] = col;
      }
      // 기본값 보정
      if (!scheme.dk1) scheme.dk1 = '#000000';
      if (!scheme.lt1) scheme.lt1 = '#FFFFFF';
      if (!scheme.dk2) scheme.dk2 = scheme.dk1;
      if (!scheme.lt2) scheme.lt2 = scheme.lt1;
    } catch (e) { /* ignore */ }
    return scheme;
  }

  function resolveZipTarget(baseDir, target) {
    if (!target) return '';
    if (/^[a-z]+:\/\//i.test(target)) return target;
    const parts = (baseDir ? baseDir.split('/') : []).concat(String(target).replace(/\\/g, '/').split('/'));
    const out = [];
    parts.forEach(function (p) {
      if (p === '' || p === '.') return;
      if (p === '..') out.pop(); else out.push(p);
    });
    return out.join('/');
  }

  function parseRelsXml(xmlText) {
    const map = {};
    if (!xmlText) return map;
    try {
      const doc = parseXml(xmlText);
      allByLocal(doc, 'Relationship').forEach(function (r) {
        map[r.getAttribute('Id')] = {
          target: r.getAttribute('Target') || '',
          type: r.getAttribute('Type') || '',
          mode: r.getAttribute('TargetMode') || ''
        };
      });
    } catch (e) { /* ignore */ }
    return map;
  }

  function pptxBgCss(bgEl, scheme) {
    if (!bgEl) return null;
    const bgPr = firstChild(bgEl, 'bgPr');
    if (bgPr) {
      const fill = pptxFillInfo(bgPr, scheme);
      if (fill) {
        if (fill.kind === 'solid') return { css: fill.color };
        if (fill.kind === 'gradient') return { css: fill.css };
        if (fill.kind === 'image') return { imageRId: fill.rId };
      }
    }
    const bgRef = firstChild(bgEl, 'bgRef');
    if (bgRef) {
      const col = pptxFirstColor(bgRef, scheme) || '#FFFFFF';
      return { css: col };
    }
    return null;
  }

  async function parsePptx(arrayBuffer, JSZip) {
    if (!JSZip) throw new Error('파워포인트 해석 라이브러리를 찾을 수 없습니다.');
    const zip = await JSZip.loadAsync(arrayBuffer);

    // 테마 색
    let themeScheme = {};
    const themeKey = resolveZipPath(zip, 'ppt/theme/theme1.xml');
    if (themeKey) themeScheme = parseThemeColors(await zip.file(themeKey).async('string'));

    // 슬라이드 목록 & 크기
    let slideCx = 12192000, slideCy = 6858000; // 기본 16:9
    const presText = await readZipText(zip, 'ppt/presentation.xml');
    const presRels = parseRelsXml(await readZipText(zip, 'ppt/_rels/presentation.xml.rels'));
    const slideTargets = [];
    if (presText) {
      try {
        const presDoc = parseXml(presText, 'presentation.xml');
        const sldSz = firstDesc(presDoc.documentElement, 'sldSz');
        if (sldSz) {
          slideCx = num(sldSz.getAttribute('cx'), slideCx) || slideCx;
          slideCy = num(sldSz.getAttribute('cy'), slideCy) || slideCy;
        }
        const rNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
        allByLocal(presDoc.documentElement, 'sldId').forEach(function (sld) {
          const rid = sld.getAttribute('r:id') || sld.getAttributeNS(rNs, 'id') || sld.getAttributeNS('http://purl.oclc.org/ooxml/officeDocument/relationships', 'id');
          const rel = presRels[rid];
          if (rel && rel.target) slideTargets.push(resolveZipTarget('ppt', rel.target));
        });
      } catch (e) { /* fall back */ }
    }
    if (!slideTargets.length) {
      const keys = Object.keys(zip.files).filter(function (k) { return /^ppt\/slides\/slide\d+\.xml$/i.test(k); });
      keys.sort(function (a, b) {
        return parseInt((a.match(/slide(\d+)/) || [])[1] || '0', 10) - parseInt((b.match(/slide(\d+)/) || [])[1] || '0', 10);
      });
      keys.forEach(function (k) { slideTargets.push(k); });
    }
    if (!slideTargets.length) throw new Error('파워포인트(.pptx) 슬라이드를 찾을 수 없습니다.');

    const slideW = 960; // PPT 슬라이드 고정 렌더 폭(px)
    const slideH = Math.round(slideW * (slideCy / slideCx) * 100) / 100;
    const pxPerEmu = slideW / slideCx;
    const pxPerPt = slideW / (slideCx / 12700); // 슬라이드 폭 기준 pt→px

    const dataUrlCache = {};
    async function mediaDataUrl(path) {
      if (!path) return null;
      if (dataUrlCache[path]) return dataUrlCache[path];
      const key = resolveZipPath(zip, path);
      if (!key) return null;
      const ext = (key.split('.').pop() || '').toLowerCase();
      let mime = guessImageMime(key);
      if (ext === 'emf' || ext === 'wmf') return null; // 브라우저 미지원 벡터
      const b64 = await zip.file(key).async('base64');
      const url = 'data:' + mime + ';base64,' + b64;
      dataUrlCache[path] = url;
      return url;
    }

    const pages = [];
    for (let si = 0; si < slideTargets.length; si++) {
      const slidePath = slideTargets[si];
      const slideText = await readZipText(zip, slidePath);
      if (!slideText) { pages.push({ html: '<div class="doc-empty-sheet">슬라이드를 읽지 못했습니다.</div>' }); continue; }
      const slideXmlPath = slidePath.replace(/^ppt\//, '');
      const relsPath = 'ppt/slides/_rels/' + (slideXmlPath.split('/').pop()) + '.rels';
      const slideRels = parseRelsXml(await readZipText(zip, relsPath));
      const baseDir = 'ppt/slides';

      // 레이아웃/마스터 정보
      let layoutPath = null, masterPath = null;
      for (const rid of Object.keys(slideRels)) {
        const rel = slideRels[rid];
        if (/slideLayout/i.test(rel.type) || /slideLayout\d+\.xml$/i.test(rel.target)) {
          layoutPath = resolveZipTarget(baseDir, rel.target);
        }
      }
      const layoutPh = {};
      let layoutBg = null;
      if (layoutPath) {
        const lt = await readZipText(zip, layoutPath);
        if (lt) {
          try {
            const ldoc = parseXml(lt, 'slideLayout');
            layoutBg = pptxBgCss(firstDesc(ldoc.documentElement, 'bg'), themeScheme);
            collectPlaceholders(ldoc.documentElement, layoutPh);
          } catch (e) { /* ignore */ }
        }
        const layoutDir = layoutPath.split('/').slice(0, -1).join('/');
        const lrelsPath = layoutDir + '/_rels/' + layoutPath.split('/').pop() + '.rels';
        const lrels = parseRelsXml(await readZipText(zip, lrelsPath));
        for (const rid of Object.keys(lrels)) {
          const rel = lrels[rid];
          if (/slideMaster/i.test(rel.type) || /slideMaster\d+\.xml$/i.test(rel.target)) {
            masterPath = resolveZipTarget(layoutDir, rel.target);
          }
        }
      }
      let masterBg = null;
      let masterStyles = { title: {}, body: {}, other: {} };
      const masterPh = {};
      if (masterPath) {
        const mt = await readZipText(zip, masterPath);
        if (mt) {
          try {
            const mdoc = parseXml(mt, 'slideMaster');
            masterBg = pptxBgCss(firstDesc(mdoc.documentElement, 'bg'), themeScheme);
            masterStyles = parseMasterTxStyles(mdoc);
            collectPlaceholders(mdoc.documentElement, masterPh);
          } catch (e) { /* ignore */ }
        }
      }

      // 슬라이드 XML
      let sdoc;
      try { sdoc = parseXml(slideText, 'slide'); } catch (e) { pages.push({ html: '<div class="doc-empty-sheet">슬라이드 XML을 해석하지 못했습니다.</div>' }); continue; }
      const root = sdoc.documentElement;
      const bgInfo = pptxBgCss(firstDesc(root, 'bg'), themeScheme) || layoutBg || masterBg;
      let bgCss = '#FFFFFF';
      if (bgInfo) {
        if (bgInfo.css) bgCss = bgInfo.css;
        else if (bgInfo.imageRId && slideRels[bgInfo.imageRId]) {
          const p = resolveZipTarget(baseDir, slideRels[bgInfo.imageRId].target);
          const url = await mediaDataUrl(p);
          if (url) bgCss = 'url("' + url + '") center / cover no-repeat #FFFFFF';
        }
      }

      const ctx = {
        scheme: themeScheme,
        slideCx: slideCx, slideCy: slideCy,
        slideW: slideW, slideH: slideH,
        pxPerEmu: pxPerEmu, pxPerPt: pxPerPt,
        rels: slideRels, baseDir: baseDir, layoutPh: layoutPh, masterPh: masterPh,
        masterStyles: masterStyles,
        mediaDataUrl: mediaDataUrl,
        counter: 0
      };

      const spTree = firstDesc(root, 'spTree');
      let shapesHtml = '';
      if (spTree) {
        shapesHtml = await renderSpTree(spTree, ctx, null, 0);
      }

      const html = ''
        + '<div class="pptx-slide" style="width:' + slideW + 'px;height:' + slideH + 'px;background:' + bgCss + ';">'
        + shapesHtml
        + '</div>';

      pages.push({
        html: html,
        slideW: slideW,
        slideH: slideH
      });
    }

    return { pages: pages, slideW: slideW, slideH: slideH, slideCx: slideCx, slideCy: slideCy };
  }

  function parseRunProps(rPr, scheme) {
    const out = {};
    if (!rPr) return out;
    const sz = parseInt(rPr.getAttribute('sz') || '', 10);
    if (isFinite(sz) && sz > 0) out.sz = sz;
    const b = rPr.getAttribute('b');
    if (b === '1' || b === 'true') out.b = true; else if (b === '0' || b === 'false') out.b = false;
    const i = rPr.getAttribute('i');
    if (i === '1' || i === 'true') out.i = true; else if (i === '0' || i === 'false') out.i = false;
    const u = rPr.getAttribute('u');
    if (u) out.u = (u !== 'none');
    const strike = rPr.getAttribute('strike');
    if (strike) out.strike = (strike !== 'noStrike');
    const fill = pptxFillInfo(rPr, scheme);
    if (fill && fill.kind === 'solid') out.color = fill.color;
    const ea = firstChild(rPr, 'ea');
    const latin = firstChild(rPr, 'latin');
    const face = (ea && ea.getAttribute('typeface')) || (latin && latin.getAttribute('typeface')) || '';
    if (face && face.charAt(0) !== '+') out.font = face;
    return out;
  }

  function parseLvlDefaults(styleEl) {
    const out = {};
    if (!styleEl) return out;
    const lvl = firstChild(styleEl, 'lvl1pPr') || firstChild(styleEl, 'defPPr');
    if (!lvl) return out;
    const algn = lvl.getAttribute('algn');
    if (algn) out.algn = algn;
    const def = firstChild(lvl, 'defRPr');
    if (def) {
      const props = parseRunProps(def, null);
      if (Object.keys(props).length) out.defRPr = props;
    }
    return out;
  }

  function parseMasterTxStyles(masterDoc) {
    const res = { title: {}, body: {}, other: {} };
    const tx = firstDesc(masterDoc.documentElement, 'txStyles');
    if (!tx) return res;
    const t = firstChild(tx, 'titleStyle');
    const b = firstChild(tx, 'bodyStyle');
    const o = firstChild(tx, 'otherStyle');
    if (t) res.title = parseLvlDefaults(t);
    if (b) res.body = parseLvlDefaults(b);
    if (o) res.other = parseLvlDefaults(o);
    return res;
  }

  function collectPlaceholders(rootEl, target) {
    allByLocal(rootEl, 'sp').forEach(function (sp) {
      const nv = firstChild(sp, 'nvSpPr');
      const nvPr = nv ? firstChild(nv, 'nvPr') : null;
      const ph = nvPr ? firstChild(nvPr, 'ph') : null;
      if (!ph) return;
      const type = ph.getAttribute('type') || 'body';
      const idx = ph.getAttribute('idx') || '';
      const xfrm = getXfrm(firstChild(sp, 'spPr'));
      const txBody = firstChild(sp, 'txBody');
      const bodyPr = txBody ? firstChild(txBody, 'bodyPr') : null;
      const lstStyle = txBody ? firstChild(txBody, 'lstStyle') : null;
      const info = {
        type: type, idx: idx, xfrm: xfrm,
        anchor: bodyPr ? (bodyPr.getAttribute('anchor') || '') : '',
        defaults: parseLvlDefaults(lstStyle)
      };
      target['type:' + type] = info;
      if (idx !== '') target['idx:' + idx] = info;
    });
  }

  function getXfrm(prEl) {
    if (!prEl) return null;
    const xfrm = prEl.localName === 'xfrm' ? prEl : firstChild(prEl, 'xfrm');
    if (!xfrm) return null;
    const off = firstChild(xfrm, 'off');
    const ext = firstChild(xfrm, 'ext');
    if (!off || !ext) return null;
    const chOff = firstChild(xfrm, 'chOff');
    const chExt = firstChild(xfrm, 'chExt');
    return {
      x: num(off.getAttribute('x'), 0), y: num(off.getAttribute('y'), 0),
      cx: num(ext.getAttribute('cx'), 0), cy: num(ext.getAttribute('cy'), 0),
      rot: num(xfrm.getAttribute('rot'), 0) / 60000,
      flipH: xfrm.getAttribute('flipH') === '1',
      flipV: xfrm.getAttribute('flipV') === '1',
      chX: chOff ? num(chOff.getAttribute('x'), 0) : null,
      chY: chOff ? num(chOff.getAttribute('y'), 0) : null,
      chCx: chExt ? num(chExt.getAttribute('cx'), 0) : null,
      chCy: chExt ? num(chExt.getAttribute('cy'), 0) : null
    };
  }
  // 그룹 좌표 → 슬라이드 절대 좌표 변환
  function mapXfrm(xfrm, group) {
    if (!xfrm) return null;
    if (!group) return xfrm;
    const sx = (group.chCx && group.chCx !== 0) ? group.cx / group.chCx : 1;
    const sy = (group.chCy && group.chCy !== 0) ? group.cy / group.chCy : 1;
    const x = group.x + (xfrm.x - (group.chX || 0)) * sx;
    const y = group.y + (xfrm.y - (group.chY || 0)) * sy;
    const cx = xfrm.cx * sx, cy = xfrm.cy * sy;
    return {
      x: x, y: y, cx: cx, cy: cy,
      rot: (xfrm.rot || 0) + (group.rot || 0),
      flipH: xfrm.flipH, flipV: xfrm.flipV
    };
  }

  function cssAlignFromPptx(algn) {
    if (algn === 'ctr') return 'center';
    if (algn === 'r') return 'right';
    if (algn === 'just' || algn === 'dist') return 'justify';
    return 'left';
  }

  function pptxParagraphsHtml(txBody, ctx, opt) {
    opt = opt || {};
    if (!txBody) return '';
    const base = opt.defaults || {};
    const baseDef = base.defRPr || {};
    const bodyPr = firstChild(txBody, 'bodyPr');
    let fontScale = 1;
    if (bodyPr) {
      const na = firstDesc(bodyPr, 'normAutofit');
      if (na) {
        const fs = parseInt(na.getAttribute('fontScale') || '', 10);
        if (isFinite(fs) && fs > 0) fontScale = clamp(fs / 100000, 0.3, 1);
      }
    }
    let html = '';
    const paras = childrenByLocal(txBody, 'p');
    paras.forEach(function (pEl) {
      const pPr = firstChild(pEl, 'pPr');
      const algnAttr = pPr ? (pPr.getAttribute('algn') || '') : '';
      const algn = algnAttr || base.algn || '';
      const lvl = pPr ? parseInt(pPr.getAttribute('lvl') || '0', 10) || 0 : 0;
      let paraDef = Object.assign({}, baseDef);
      if (pPr) {
        const def = firstChild(pPr, 'defRPr');
        if (def) paraDef = Object.assign(paraDef, parseRunProps(def, ctx.scheme));
      }
      let bullet = '';
      let indentPx = 0;
      if (pPr) {
        const buChar = firstChild(pPr, 'buChar');
        const buAuto = firstChild(pPr, 'buAutoNum');
        if (buChar) bullet = buChar.getAttribute('char') || '•';
        else if (buAuto) bullet = '•';
        if (pPr.getAttribute('marL')) indentPx += num(pPr.getAttribute('marL'), 0) * ctx.pxPerEmu;
        if (lvl > 0) indentPx += lvl * 18;
      }
      let lineHeightCss = '';
      if (pPr) {
        const lnSpc = firstChild(pPr, 'lnSpc');
        if (lnSpc) {
          const pct = firstChild(lnSpc, 'spcPct');
          const pts = firstChild(lnSpc, 'spcPts');
          if (pct) {
            const v = num(pct.getAttribute('val'), 100000) / 100000;
            if (v > 0.5 && v < 3) lineHeightCss = 'line-height:' + (v * 100).toFixed(0) + '%' + ';';
          } else if (pts) {
            const v = num(pts.getAttribute('val'), 0) / 100 * ctx.pxPerPt;
            if (v > 0) lineHeightCss = 'line-height:' + v.toFixed(1) + 'px;';
          }
        }
        const spcBef = firstChild(pPr, 'spcBef');
        if (spcBef) {
          const pts = firstChild(spcBef, 'spcPts');
          if (pts) lineHeightCss += 'margin-top:' + (num(pts.getAttribute('val'), 0) / 100 * ctx.pxPerPt).toFixed(1) + 'px;';
          const pct = firstChild(spcBef, 'spcPct');
          if (pct) {
            const v = num(pct.getAttribute('val'), 0) / 100000;
            if (v > 0) lineHeightCss += 'margin-top:' + (v * 18 * ctx.pxPerPt).toFixed(1) + 'px;';
          }
        }
        const spcAft = firstChild(pPr, 'spcAft');
        if (spcAft) {
          const pts = firstChild(spcAft, 'spcPts');
          if (pts) lineHeightCss += 'margin-bottom:' + (num(pts.getAttribute('val'), 0) / 100 * ctx.pxPerPt).toFixed(1) + 'px;';
        }
      }

      const runsHtml = pptxRunsHtml(pEl, ctx, fontScale, paraDef);
      if (!runsHtml && !bullet) {
        html += '<p class="pp-p" style="text-align:' + cssAlignFromPptx(algn) + ';' + lineHeightCss + (indentPx ? 'padding-left:' + indentPx.toFixed(1) + 'px;' : '') + 'height:1em;"></p>';
        return;
      }
      const bulletHtml = bullet ? '<span class="pp-bullet">' + esc(bullet) + '\u00a0</span>' : '';
      html += '<p class="pp-p" style="text-align:' + cssAlignFromPptx(algn) + ';' + lineHeightCss + (indentPx ? 'padding-left:' + indentPx.toFixed(1) + 'px;' : '') + '">' + bulletHtml + runsHtml + '</p>';
    });
    return html;
  }

  function pptxRunsHtml(pEl, ctx, fontScale, paraDef) {
    paraDef = paraDef || {};
    let html = '';
    for (let i = 0; i < pEl.children.length; i++) {
      const node = pEl.children[i];
      const ln = node.localName;
      if (ln === 'r' || ln === 'fld') {
        const rPr = firstChild(node, 'rPr');
        const t = firstChild(node, 't');
        let text = t ? t.textContent : '';
        if (!text) continue;
        const props = Object.assign({}, paraDef, parseRunProps(rPr, ctx.scheme));
        const sz = props.sz || 1800;
        const px = sz / 100 * ctx.pxPerPt * fontScale;
        let style = 'font-size:' + px.toFixed(1) + 'px;';
        if (props.b) style += 'font-weight:700;';
        if (props.i) style += 'font-style:italic;';
        const deco = [];
        if (props.u) deco.push('underline');
        if (props.strike) deco.push('line-through');
        if (deco.length) style += 'text-decoration:' + deco.join(' ') + ';';
        if (props.color) style += 'color:' + props.color + ';';
        if (props.font) style += 'font-family:\'' + String(props.font).replace(/'/g, '') + '\', Pretendard, \'Malgun Gothic\', sans-serif;';
        html += '<span style="' + style + '">' + esc(text) + '</span>';
      } else if (ln === 'br') {
        html += '<br>';
      }
    }
    return html;
  }

  function pptxBoxStyle(xfrm, ctx, extra) {
    const left = xfrm.x / ctx.slideCx * 100;
    const top = xfrm.y / ctx.slideCy * 100;
    const width = xfrm.cx / ctx.slideCx * 100;
    const height = xfrm.cy / ctx.slideCy * 100;
    let s = 'left:' + left.toFixed(3) + '%;top:' + top.toFixed(3) + '%;width:' + width.toFixed(3) + '%;height:' + height.toFixed(3) + '%;';
    if (xfrm.rot) s += 'transform:rotate(' + xfrm.rot.toFixed(1) + 'deg);';
    if (xfrm.flipH) s += '--flip-h:1;';
    return s + (extra || '');
  }

  async function renderSpTree(spTree, ctx, group, depth) {
    if (depth > 4) return '';
    let html = '';
    const children = Array.from(spTree.children);
    for (const node of children) {
      const ln = node.localName;
      if (ln === 'sp') {
        html += await renderSp(node, ctx, group);
      } else if (ln === 'pic') {
        html += await renderPic(node, ctx, group);
      } else if (ln === 'graphicFrame') {
        html += await renderGraphicFrame(node, ctx, group);
      } else if (ln === 'grpSp') {
        const grpXfrmRaw = getXfrm(firstChild(node, 'grpSpPr'));
        let grp = null;
        if (grpXfrmRaw) {
          const gx = mapXfrm({ x: grpXfrmRaw.x, y: grpXfrmRaw.y, cx: grpXfrmRaw.cx, cy: grpXfrmRaw.cy, rot: grpXfrmRaw.rot },
            group);
          grp = {
            x: gx.x, y: gx.y, cx: gx.cx, cy: gx.cy, rot: gx.rot || 0,
            chX: grpXfrmRaw.chX, chY: grpXfrmRaw.chY, chCx: grpXfrmRaw.chCx, chCy: grpXfrmRaw.chCy
          };
        } else grp = group;
        html += await renderSpTree(node, ctx, grp, depth + 1);
      }
      // cxnSp (연결선) 등은 생략
    }
    return html;
  }

  function getPlaceholder(nvPr) {
    if (!nvPr) return null;
    const ph = firstChild(nvPr, 'ph');
    if (!ph) return null;
    return { type: ph.getAttribute('type') || 'body', idx: ph.getAttribute('idx') || '' };
  }

  async function renderSp(sp, ctx, group) {
    const nv = firstChild(sp, 'nvSpPr');
    const nvPr = nv ? firstChild(nv, 'nvPr') : null;
    const ph = getPlaceholder(nvPr);
    const spPr = firstChild(sp, 'spPr');
    let xfrmRaw = getXfrm(spPr);
    let xfrm = mapXfrm(xfrmRaw, group);
    // 플레이스홀더: 레이아웃/마스터에서 위치·정렬·기본 글자 서식 상속
    let lp = null, mp = null, textDefaults = null, phAnchor = '';
    if (ph) {
      const typeAlt = ph.type === 'ctrTitle' ? 'title' : (ph.type === 'subTitle' ? 'body' : (ph.type === 'obj' ? 'body' : ph.type));
      lp = (ph.idx !== '' && ctx.layoutPh['idx:' + ph.idx]) || ctx.layoutPh['type:' + ph.type] || ctx.layoutPh['type:' + typeAlt] || null;
      mp = (ph.idx !== '' && ctx.masterPh['idx:' + ph.idx]) || ctx.masterPh['type:' + ph.type] || ctx.masterPh['type:' + typeAlt] || null;
      if (!xfrm) {
        const src = (lp && lp.xfrm) ? lp : ((mp && mp.xfrm) ? mp : null);
        if (src) xfrm = mapXfrm(src.xfrm, null);
      }
      const masterKey = (ph.type === 'title' || ph.type === 'ctrTitle') ? 'title'
        : ((ph.type === 'body' || ph.type === 'subTitle' || ph.type === 'obj' || ph.type === 'norm') ? 'body' : 'other');
      const ms = (ctx.masterStyles && ctx.masterStyles[masterKey]) || {};
      textDefaults = { algn: (lp && lp.defaults && lp.defaults.algn) || ms.algn || '', defRPr: Object.assign({}, ms.defRPr || {}) };
      if (lp && lp.defaults && lp.defaults.defRPr) textDefaults.defRPr = Object.assign(textDefaults.defRPr, lp.defaults.defRPr);
      phAnchor = (lp && lp.anchor) || (mp && mp.anchor) || '';
    }
    const txBody = firstChild(sp, 'txBody');
    const textHtml = txBody ? pptxParagraphsHtml(txBody, ctx, { defaults: textDefaults || {} }) : '';
    if (!xfrm) {
      if (!textHtml) return '';
      // 좌표를 알 수 없는 도형은 상단부터 세로로 쌓아 표시
      const topPct = 6 + ctx.counter * 12;
      ctx.counter++;
      return '<div class="pp-shape pp-flow" style="left:6%;top:' + topPct + '%;width:88%;">' + (textHtml || '') + '</div>';
    }
    if (xfrm.cx <= 0 || xfrm.cy <= 0) {
      if (!textHtml) return '';
      // 크기 없는 텍스트 상자(제목 등): 텍스트만 흐름 배치
      const topPct = 6 + ctx.counter * 12;
      ctx.counter++;
      return '<div class="pp-shape pp-flow" style="left:6%;top:' + topPct + '%;width:88%;">' + textHtml + '</div>';
    }

    const styleEl = firstChild(sp, 'style');
    // 채우기
    let fill = pptxFillInfo(spPr, ctx.scheme);
    if ((!fill || fill.kind === 'none') && styleEl) {
      const fillRef = firstChild(styleEl, 'fillRef');
      if (fillRef && parseInt(fillRef.getAttribute('idx') || '0', 10) > 0) {
        const col = pptxFirstColor(fillRef, ctx.scheme);
        if (col) fill = { kind: 'solid', color: col };
      }
    }
    let bg = '';
    if (fill && fill.kind === 'solid') bg = 'background:' + fill.color + ';';
    else if (fill && fill.kind === 'gradient') bg = 'background:' + fill.css + ';';

    // 선
    let border = '';
    const lnEl = spPr ? firstChild(spPr, 'ln') : null;
    if (lnEl) {
      const noFill = firstChild(lnEl, 'noFill');
      if (!noFill) {
        const lnFill = pptxFillInfo(lnEl, ctx.scheme);
        const wPx = Math.max(1, num(lnEl.getAttribute('w'), 12700) * ctx.pxPerEmu);
        if (lnFill && lnFill.kind === 'solid') border = 'border:' + wPx.toFixed(1) + 'px solid ' + lnFill.color + ';';
      }
    } else if (styleEl) {
      const lnRef = firstChild(styleEl, 'lnRef');
      if (lnRef && parseInt(lnRef.getAttribute('idx') || '0', 10) > 0) {
        const col = pptxFirstColor(lnRef, ctx.scheme);
        if (col) border = 'border:1px solid ' + col + ';';
      }
    }

    // 모양
    const prstGeom = spPr ? firstChild(spPr, 'prstGeom') : null;
    const prst = prstGeom ? (prstGeom.getAttribute('prst') || 'rect') : 'rect';
    if (prst === 'line') return ''; // 단순 선은 생략
    let radius = '';
    if (prst === 'ellipse' || prst === 'circle') radius = 'border-radius:50%;';
    else if (/round/i.test(prst)) radius = 'border-radius:10px;';

    // 텍스트 정렬(세로)
    let anchorCss = 'justify-content:flex-start;';
    let insets = '';
    if (txBody) {
      const bodyPr = firstChild(txBody, 'bodyPr');
      if (bodyPr) {
        const anchor = bodyPr.getAttribute('anchor') || phAnchor;
        if (anchor === 'ctr') anchorCss = 'justify-content:center;';
        else if (anchor === 'b') anchorCss = 'justify-content:flex-end;';
        else if (anchor === 'just' || anchor === 'dist') anchorCss = 'justify-content:center;';
        const lIns = bodyPr.getAttribute('lIns'), rIns = bodyPr.getAttribute('rIns'), tIns = bodyPr.getAttribute('tIns'), bIns = bodyPr.getAttribute('bIns');
        const px = function (v, d) { return (v != null ? num(v, d) : d) * ctx.pxPerEmu; };
        insets = 'padding:' + px(tIns, 45720).toFixed(1) + 'px ' + px(rIns, 91440).toFixed(1) + 'px ' + px(bIns, 45720).toFixed(1) + 'px ' + px(lIns, 91440).toFixed(1) + 'px;';
      }
    }

    const boxStyle = pptxBoxStyle(xfrm, ctx, bg + border + radius + 'overflow:hidden;');
    let inner = '';
    if (txBody) {
      inner = '<div class="pp-text" style="' + anchorCss + insets + '">' + textHtml + '</div>';
    }
    return '<div class="pp-shape" style="' + boxStyle + '">' + inner + '</div>';
  }

  async function renderPic(pic, ctx, group) {
    const spPr = firstChild(pic, 'spPr');
    const xfrm = mapXfrm(getXfrm(spPr), group);
    if (!xfrm) return '';
    const blipFill = firstChild(pic, 'blipFill');
    const blip = blipFill ? firstDesc(blipFill, 'blip') : null;
    if (!blip) return '';
    const rNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const rid = blip.getAttribute('r:embed') || blip.getAttributeNS(rNs, 'embed') || blip.getAttribute('embed');
    const rel = rid ? ctx.rels[rid] : null;
    if (!rel) return '';
    const path = resolveZipTarget(ctx.baseDir, rel.target);
    const url = await ctx.mediaDataUrl(path);
    if (!url) return '';
    const boxStyle = pptxBoxStyle(xfrm, ctx, 'overflow:hidden;');
    return '<div class="pp-shape pp-pic" style="' + boxStyle + '"><img src="' + url + '" alt="" draggable="false"></div>';
  }

  async function renderGraphicFrame(gf, ctx, group) {
    const xfrmRaw = getXfrm(firstChild(gf, 'xfrm'));
    const xfrm = mapXfrm(xfrmRaw, group);
    if (!xfrm) return '';
    const tbl = firstDesc(gf, 'tbl');
    if (!tbl) return '';
    const gridEl = firstChild(tbl, 'tblGrid');
    const colWidths = gridEl ? childrenByLocal(gridEl, 'gridCol').map(function (c) { return num(c.getAttribute('w'), 0); }) : [];
    const totalW = colWidths.reduce(function (a, b) { return a + b; }, 0) || 1;
    let html = '<table class="pp-table">';
    if (colWidths.length) {
      html += '<colgroup>' + colWidths.map(function (w) { return '<col style="width:' + (w / totalW * 100).toFixed(2) + '%;">'; }).join('') + '</colgroup>';
    }
    html += '<tbody>';
    childrenByLocal(tbl, 'tr').forEach(function (tr) {
      const hPx = Math.max(12, num(tr.getAttribute('h'), 0) * ctx.pxPerEmu);
      html += '<tr style="height:' + hPx.toFixed(1) + 'px;">';
      childrenByLocal(tr, 'tc').forEach(function (tc) {
        const tcPr = firstChild(tc, 'tcPr');
        let bg = '', border = '1px solid #94A3B8', colorCss = '';
        if (tcPr) {
          const fill = pptxFillInfo(tcPr, ctx.scheme);
          if (fill && fill.kind === 'solid') bg = 'background:' + fill.color + ';';
          else if (fill && fill.kind === 'gradient') bg = 'background:' + fill.css + ';';
          const lnL = firstChild(tcPr, 'lnL'), lnR = firstChild(tcPr, 'lnR'), lnT = firstChild(tcPr, 'lnT'), lnB = firstChild(tcPr, 'lnB');
          [lnL, lnR, lnT, lnB].forEach(function (ln) {
            if (ln) {
              const f = pptxFillInfo(ln, ctx.scheme);
              if (f && f.kind === 'none') border = 'none';
            }
          });
        }
        const span = (tc.getAttribute('gridSpan') ? ' colspan="' + tc.getAttribute('gridSpan') + '"' : '') + (tc.getAttribute('rowSpan') ? ' rowspan="' + tc.getAttribute('rowSpan') + '"' : '');
        const txBody = firstChild(tc, 'txBody');
        const cellHtml = txBody ? pptxParagraphsHtml(txBody, ctx) : '';
        html += '<td' + span + ' style="' + bg + (border === 'none' ? 'border:none;' : 'border:' + border + ';') + 'padding:4px 6px;vertical-align:top;overflow:hidden;">' + cellHtml + '</td>';
      });
      html += '</tr>';
    });
    html += '</tbody></table>';
    return '<div class="pp-shape pp-table-frame" style="' + pptxBoxStyle(xfrm, ctx, 'overflow:hidden;') + '">' + html + '</div>';
  }

  global.INGParsers = {
    version: '1.0.0',
    parseWorkbook: parseWorkbook,
    parseDocx: parseDocx,
    parseHwpx: parseHwpx,
    parsePptx: parsePptx,
    decodeTextBuffer: decodeTextBuffer,
    _esc: esc
  };
})(typeof window !== 'undefined' ? window : globalThis);
