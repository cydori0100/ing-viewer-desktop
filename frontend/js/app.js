/* =====================================================================
 * 잉뷰어 (ING Viewer) — 앱 로직
 *  - 파일 열기 / 드래그 앤 드롭 / 페이지 이동 / 확대·축소
 *  - 자유 위치 서명(손글씨 · 타이핑) 배치 · 이동 · 크기 조절 · 확정
 *  - PDF / PNG 저장 (html2canvas + jsPDF)
 * ===================================================================== */
(function () {
  'use strict';

  const VENDOR = 'vendor/';
  const FONTS = {
    pen: { css: "'Nanum Pen', 'Nanum Pen Script', cursive", weight: 400 },
    serif: { css: "Hahmlet, 'Noto Serif KR', Batang, 바탕, serif", weight: 400 },
    sans: { css: "Pretendard, 'Malgun Gothic', 'Apple SD Gothic Neo', sans-serif", weight: 800 }
  };
  const IMAGE_EXTS = ['jpg', 'jpeg', 'png', 'webp', 'gif', 'bmp'];
  const LEGACY_EXTS = ['hwp', 'doc', 'ppt'];
  const LEGACY_MSG = '구형 바이너리 포맷(.hwp/.doc/.ppt)은 서버 변환 API 연동이 필요합니다. .hwpx/.docx/.pptx/.pdf로 저장해 열면 바로 지원됩니다';
  const DOC_TYPES = ['excel', 'docx', 'hwpx', 'pptx', 'pdf'];

  function $(id) { return document.getElementById(id); }
  function clamp(v, a, b) { return Math.max(a, Math.min(b, v)); }
  function nextFrame() { return new Promise(function (r) { requestAnimationFrame(function () { r(); }); }); }
  function escapeHtml(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  function escapeAttr(s) { return escapeHtml(s); }
  function getExt(name) {
    const parts = String(name || '').split('.');
    return parts.length > 1 ? parts.pop().toLowerCase() : '';
  }
  function baseName(name) {
    const n = String(name || '문서');
    const i = n.lastIndexOf('.');
    return (i > 0 ? n.slice(0, i) : n).replace(/[\\/:*?"<>|]/g, '_').trim() || '문서';
  }
  function formatSize(bytes) {
    const n = Number(bytes) || 0;
    if (n < 1024) return n + ' B';
    if (n < 1024 * 1024) return (n / 1024).toFixed(n < 10240 ? 1 : 0) + ' KB';
    return (n / 1024 / 1024).toFixed(1) + ' MB';
  }

  /* ---------- DOM 캐시 ---------- */
  const els = {
    workspace: $('workspace'), sidebarLeft: $('sidebarLeft'), thumbList: $('thumbList'),
    sideLabel: $('sideLabel'), sideCount: $('sideCount'),
    canvasArea: $('canvasArea'), placeBanner: $('placeBanner'), placeCancelBtn: $('placeCancelBtn'),
    loadingState: $('loadingState'), loadingText: $('loadingText'),
    emptyState: $('emptyState'), noticeCard: $('noticeCard'), noticeIcon: $('noticeIcon'),
    noticeTitle: $('noticeTitle'), noticeMsg: $('noticeMsg'), noticeFile: $('noticeFile'), noticeOpenBtn: $('noticeOpenBtn'),
    paperStage: $('paperStage'), docPaper: $('docPaper'), docBody: $('docBody'), sigLayer: $('sigLayer'),
    panelRight: $('panelRight'), panelHead: $('panelHead'), sheetBar: $('sheetBar'), sheetBarBadge: $('sheetBarBadge'), sheetToggleBtn: $('sheetToggleBtn'),
    subTabs: $('subTabs'), pagePill: $('pagePill'), pageLabel: $('pageLabel'),
    prevPageBtn: $('prevPageBtn'), nextPageBtn: $('nextPageBtn'),
    zoomPill: $('zoomPill'), zoomLabel: $('zoomLabel'), zoomInBtn: $('zoomInBtn'), zoomOutBtn: $('zoomOutBtn'),
    headerSignBtn: $('headerSignBtn'), closeDocBtn: $('closeDocBtn'),
    docTabsBar: $('docTabsBar'), docTabsScroll: $('docTabsScroll'), tabAddBtn: $('tabAddBtn'),
    openBtnPc: $('openBtnPc'), openBtnMobile: $('openBtnMobile'), openBtnEmpty: $('openBtnEmpty'),
    saveWrap: $('saveWrap'), saveMenuBtn: $('saveMenuBtn'), saveMenu: $('saveMenu'),
    menuSavePdf: $('menuSavePdf'), menuSavePng: $('menuSavePng'),
    savePdfBtn: $('savePdfBtn'), savePngBtn: $('savePngBtn'),
    fileInput: $('fileInput'), dropOverlay: $('dropOverlay'), toast: $('toast'),
    modalBackdrop: $('modalBackdrop'), modalIcon: $('modalIcon'), modalTitle: $('modalTitle'),
    modalMsg: $('modalMsg'), modalExtra: $('modalExtra'), modalActions: $('modalActions'),
    customConfirmModal: $('customConfirmModal'), confirmIcon: $('confirmIcon'), confirmTitle: $('confirmTitle'),
    confirmMsg: $('confirmMsg'), confirmCancel: $('customConfirmCancel'), confirmOk: $('customConfirmOk'),
    tabHand: $('tabHand'), tabType: $('tabType'), handWrap: $('handWrap'), typeWrap: $('typeWrap'),
    padWrap: $('padWrap'), sigCanvas: $('sigCanvas'), padHint: $('padHint'), clearPadBtn: $('clearPadBtn'),
    placeHandBtn: $('placeHandBtn'), placeTypeBtn: $('placeTypeBtn'),
    typeInput: $('typeInput'), fontOpts: document.querySelectorAll('.font-opt'),
    colorDots: document.querySelectorAll('.color-dot'),
    sigCountTip: $('sigCountTip'), sigCountNum: $('sigCountNum'), clearSigsBtn: $('clearSigsBtn')
  };
  const DEFAULT_SUBBAR_HTML = els.subTabs.innerHTML;
  const padCanvas = els.sigCanvas;
  const padCtx = padCanvas.getContext('2d');

  /* ---------- 상태 ---------- */
  const state = {
    doc: null,
    mode: 'empty',          // empty | notice | image | excel | docx | hwpx | pptx | pdf
    page: 0,
    zoom: 100,
    sigSeq: 0,
    editingId: null,
    placing: false,
    sheetCollapsed: false,
    currentMode: 'hand',
    currentColor: '#0B3568',
    currentFont: 'pen',
    exporting: false,
    loadToken: 0,
    pdfPending: null
  };
  const pad = { strokes: [], cur: null, dpr: 1 };
  let modalBlobUrl = null;
  let saveMenuOpen = false;

  /* ---------- 멀티 문서 탭 ---------- */
  const tabs = [];          // 각 탭: { id, doc, page, zoom, scrollTop, scrollLeft }
  let activeTabId = null;
  let tabSeq = 0;
  const NO_DOC_TYPES = ['empty', 'notice'];

  function activeTab() {
    for (let i = 0; i < tabs.length; i++) if (tabs[i].id === activeTabId) return tabs[i];
    return null;
  }
  function tabIndexById(id) {
    for (let i = 0; i < tabs.length; i++) if (tabs[i].id === id) return i;
    return -1;
  }
  function countDocSigs(doc) {
    if (!doc || !doc.pages) return 0;
    let n = 0;
    doc.pages.forEach(function (p) { if (p && p.sigs) n += p.sigs.length; });
    return n;
  }
  function saveViewToActiveTab() {
    const t = activeTab();
    if (!t || !state.doc) return;
    t.page = state.page;
    t.zoom = state.zoom;
    t.scrollTop = els.canvasArea.scrollTop;
    t.scrollLeft = els.canvasArea.scrollLeft;
  }
  function typeIcon(type) {
    return ({ excel: '📊', docx: '📝', hwpx: '📄', pptx: '📑', pdf: '📕', image: '🖼️' })[type] || '📄';
  }

  function renderTabsBar() {
    if (!els.docTabsBar) return;
    els.docTabsBar.classList.toggle('hidden', tabs.length === 0);
    els.docTabsScroll.innerHTML = '';
    tabs.forEach(function (t) {
      const item = document.createElement('div');
      item.className = 'doc-tab-item' + (t.id === activeTabId ? ' active' : '');
      item.dataset.tabId = t.id;
      item.setAttribute('role', 'tab');
      item.setAttribute('aria-selected', t.id === activeTabId ? 'true' : 'false');
      item.tabIndex = 0;
      item.title = t.doc.fileName;

      const ico = document.createElement('span');
      ico.className = 'doc-tab-ico';
      ico.textContent = typeIcon(t.doc.type);
      ico.setAttribute('aria-hidden', 'true');
      item.appendChild(ico);

      const name = document.createElement('span');
      name.className = 'doc-tab-name';
      name.textContent = t.doc.fileName;
      item.appendChild(name);

      const closeBtn = document.createElement('button');
      closeBtn.type = 'button';
      closeBtn.className = 'doc-tab-close';
      closeBtn.dataset.tabClose = t.id;
      closeBtn.title = '이 탭 닫기';
      closeBtn.setAttribute('aria-label', t.doc.fileName + ' 탭 닫기');
      closeBtn.textContent = '✕';
      item.appendChild(closeBtn);

      item.addEventListener('click', function (e) {
        if (e.target && e.target.closest && e.target.closest('.doc-tab-close')) return;
        activateTab(t.id);
      });
      item.addEventListener('keydown', function (e) {
        if (e.target && e.target.closest && e.target.closest('.doc-tab-close')) return;
        if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); activateTab(t.id); }
      });
      closeBtn.addEventListener('click', function (e) {
        e.stopPropagation();
        closeTab(t.id);
      });
      els.docTabsScroll.appendChild(item);
    });
    // 활성 탭이 잘 보이도록 가로 스크롤 위치 조정(넘치면 활성 탭을 가운데로)
    const act = els.docTabsScroll.querySelector('.doc-tab-item.active');
    if (act && !els.docTabsBar.classList.contains('hidden')) {
      const sr = els.docTabsScroll.getBoundingClientRect();
      const ar = act.getBoundingClientRect();
      if (sr.width > 0 && els.docTabsScroll.scrollWidth > els.docTabsScroll.clientWidth + 1) {
        const target = els.docTabsScroll.scrollLeft + (ar.left - sr.left) - (sr.width - ar.width) / 2;
        els.docTabsScroll.scrollLeft = Math.max(0, target);
      }
    }
  }

  function isDocMode() { return !!state.doc && DOC_TYPES.indexOf(state.doc.type) >= 0; }
  function currentPageObj() { return state.doc ? state.doc.pages[state.page] : null; }
  function findSigEl(id) { return els.sigLayer.querySelector('.floating-sig[data-id="' + id + '"]'); }

  /* ---------- 토스트 ---------- */
  let toastTimer = null;
  function showToast(msg, ms) {
    els.toast.textContent = msg;
    els.toast.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { els.toast.classList.remove('show'); }, ms || 2400);
  }

  /* ---------- 모달 ---------- */
  function showModal(opts) {
    els.modalIcon.textContent = opts.icon || 'ℹ️';
    els.modalTitle.textContent = opts.title || '';
    els.modalMsg.innerHTML = opts.msg || '';
    els.modalExtra.innerHTML = opts.extraHtml || '';
    els.modalActions.innerHTML = '';
    (opts.actions || []).forEach(function (act) {
      let el;
      if (act.href) {
        el = document.createElement('a');
        el.className = act.cls || 'btn';
        el.href = act.href;
        if (act.download) { el.setAttribute('download', act.download); el.setAttribute('rel', 'noopener'); }
        el.textContent = act.label;
        if (act.onClick) el.addEventListener('click', function (e) { act.onClick(e); });
      } else {
        el = document.createElement('button');
        el.type = 'button';
        el.className = act.cls || 'btn';
        el.textContent = act.label;
        if (act.onClick) el.addEventListener('click', act.onClick);
      }
      els.modalActions.appendChild(el);
    });
    els.modalBackdrop.hidden = false;
  }
  function hideModal() {
    els.modalBackdrop.hidden = true;
    els.modalExtra.innerHTML = '';
    els.modalActions.innerHTML = '';
    state.pdfPending = null;
    // blob URL은 모달 닫을 때 정리 (약간의 여유)
    if (modalBlobUrl) {
      const u = modalBlobUrl;
      modalBlobUrl = null;
      setTimeout(function () { try { URL.revokeObjectURL(u); } catch (e) { /* ignore */ } }, 30000);
    }
  }

  /* ---------- 커스텀 확인 모달 (window.confirm 대체 — 웹·미니앱 웹뷰 공통) ---------- */
  let confirmResolver = null;
  function openConfirmModal(opts) {
    opts = opts || {};
    return new Promise(function (resolve) {
      if (confirmResolver) { const prev = confirmResolver; confirmResolver = null; prev(false); }
      confirmResolver = resolve;
      els.confirmIcon.textContent = opts.icon || '❓';
      els.confirmTitle.textContent = opts.title || '확인';
      els.confirmMsg.textContent = opts.msg || '';
      els.confirmOk.textContent = opts.okLabel || '확인';
      els.confirmOk.className = 'btn ' + (opts.danger === false ? 'btn-primary' : 'btn-danger');
      els.confirmCancel.textContent = opts.cancelLabel || '취소';
      els.customConfirmModal.hidden = false;
      setTimeout(function () { try { els.confirmCancel.focus(); } catch (e) { /* ignore */ } }, 0);
    });
  }
  function resolveConfirm(ok) {
    if (els.customConfirmModal.hidden) return;
    els.customConfirmModal.hidden = true;
    const r = confirmResolver;
    confirmResolver = null;
    if (r) r(!!ok);
  }
  els.confirmCancel.addEventListener('click', function () { resolveConfirm(false); });
  els.confirmOk.addEventListener('click', function () { resolveConfirm(true); });
  els.customConfirmModal.addEventListener('click', function (e) {
    if (e.target === els.customConfirmModal) resolveConfirm(false);
  });

  /* ---------- 모바일 하단 서명 시트 (접기 / 올리기) ---------- */
  const mqMobile = window.matchMedia('(max-width: 900px)');
  function isMobileSheet() { return mqMobile.matches; }
  function setSheetCollapsed(collapsed) {
    const next = !!collapsed;
    state.sheetCollapsed = next;
    els.panelRight.classList.toggle('sheet-collapsed', next);
    document.body.classList.toggle('sheet-collapsed', next);
    if (els.sheetBar) {
      els.sheetBar.setAttribute('aria-expanded', next ? 'false' : 'true');
      els.sheetBar.setAttribute('aria-label', next ? '서명 만들기 및 저장 패널 올리기' : '서명 만들기 및 저장 패널 내리기');
    }
    if (els.sheetToggleBtn) {
      els.sheetToggleBtn.textContent = next ? '⌃ 올리기' : '⌄ 내리기';
      els.sheetToggleBtn.setAttribute('aria-expanded', next ? 'false' : 'true');
      els.sheetToggleBtn.setAttribute('aria-label', next ? '서명 패널 올리기' : '서명 패널 내리기');
    }
    if (!next && isMobileSheet()) {
      requestAnimationFrame(function () { resizePad(); });
      setTimeout(function () { resizePad(); }, 300);
    }
  }
  function toggleSheet() { setSheetCollapsed(!state.sheetCollapsed); }
  if (els.sheetBar) els.sheetBar.addEventListener('click', function () { if (isMobileSheet()) setSheetCollapsed(false); });
  if (els.panelHead) els.panelHead.addEventListener('click', function () { if (isMobileSheet()) toggleSheet(); });
  function onMobileMqChange() { setSheetCollapsed(isMobileSheet()); }
  if (mqMobile.addEventListener) mqMobile.addEventListener('change', onMobileMqChange);
  else if (mqMobile.addListener) mqMobile.addListener(onMobileMqChange);

  /* ---------- 파일 선택 / 드래그 앤 드롭 ---------- */
  function triggerFileOpen() {
    // 인앱 브라우저에서 안내를 닫았더라도 파일을 열려는 순간 다시 명확히 안내
    if (inApp.detected && inApp.dismissed && inApp.showBanner) inApp.showBanner();
    els.fileInput.click();
  }
  els.openBtnPc.addEventListener('click', triggerFileOpen);
  els.openBtnMobile.addEventListener('click', triggerFileOpen);
  els.openBtnEmpty.addEventListener('click', triggerFileOpen);
  els.noticeOpenBtn.addEventListener('click', triggerFileOpen);
  els.tabAddBtn.addEventListener('click', triggerFileOpen);
  els.closeDocBtn.addEventListener('click', function () { closeActiveTab(); });

  els.fileInput.addEventListener('change', function (e) {
    const f = e.target.files && e.target.files[0];
    e.target.value = '';
    if (f) handleFiles([f]);
  });

  function hasFileDrag(e) {
    return e.dataTransfer && Array.prototype.indexOf.call(e.dataTransfer.types || [], 'Files') >= 0;
  }
  let dragDepth = 0;
  window.addEventListener('dragenter', function (e) {
    if (!hasFileDrag(e)) return;
    e.preventDefault();
    dragDepth++;
    document.body.classList.add('dragging-file');
  });
  window.addEventListener('dragover', function (e) {
    if (!hasFileDrag(e)) return;
    e.preventDefault();
    try { e.dataTransfer.dropEffect = 'copy'; } catch (err) { /* ignore */ }
  });
  window.addEventListener('dragleave', function (e) {
    if (!hasFileDrag(e)) return;
    dragDepth = Math.max(0, dragDepth - 1);
    if (dragDepth === 0) document.body.classList.remove('dragging-file');
  });
  window.addEventListener('drop', function (e) {
    if (!hasFileDrag(e)) return;
    e.preventDefault();
    dragDepth = 0;
    document.body.classList.remove('dragging-file');
    const files = e.dataTransfer.files;
    if (files && files.length) handleFiles(files);
  });

  function handleFiles(files) {
    if (!files || !files.length) return;
    const file = files[0];
    if (files.length > 1) showToast('파일은 한 번에 하나씩 열 수 있어요. "' + file.name + '"을(를) 엽니다.');
    openFile(file);
  }

  function showLoadingState(text) {
    els.loadingText.textContent = text || '문서를 여는 중…';
    els.loadingState.classList.remove('hidden');
    els.emptyState.classList.add('hidden');
    els.noticeCard.classList.add('hidden');
    els.paperStage.classList.add('hidden');
  }
  function hideLoadingState() {
    els.loadingState.classList.add('hidden');
  }

  function showNotice(icon, title, msg, fileName) {
    state.loadToken++;
    cancelPlacement();
    activeTabId = null;
    state.doc = null;
    state.mode = 'notice';
    state.page = 0;
    state.zoom = 100;
    state.editingId = null;
    state.pdfPending = null;
    hideLoadingState();
    els.noticeIcon.textContent = icon || '⚠️';
    els.noticeTitle.textContent = title || '';
    els.noticeMsg.textContent = msg || '';
    els.noticeFile.textContent = fileName ? ('선택한 파일: ' + fileName) : '';
    els.paperStage.classList.add('hidden');
    els.docBody.innerHTML = '';
    els.sigLayer.innerHTML = '';
    els.sigLayer.style.display = '';
    els.subTabs.innerHTML = DEFAULT_SUBBAR_HTML;
    updateSigCount();
    renderTabsBar();
    applyModeUI();
    updateNav();
  }

  /* ---------- 파일 열기 ---------- */
  async function openFile(file) {
    closeSaveMenu();
    hideModal();
    cancelPlacement();
    // 로딩 화면으로 숨기기 전에 지금 보던 탭의 위치(페이지·줌·스크롤)를 먼저 저장
    saveViewToActiveTab();
    // 이미 같은 이름·크기로 열린 탭이 있으면 그 탭으로 이동
    for (let i = 0; i < tabs.length; i++) {
      const d = tabs[i].doc;
      if (d && d.fileName === file.name && d.fileSize === file.size) {
        hideLoadingState();
        showToast('이미 열린 파일이에요. 열린 탭으로 이동합니다.');
        await activateTab(tabs[i].id);
        return;
      }
    }
    const token = ++state.loadToken;
    const ext = getExt(file.name);
    showLoadingState('"' + file.name + '" 여는 중…');
    await nextFrame();

    try {
      // 이미지
      if (IMAGE_EXTS.indexOf(ext) >= 0 || (file.type && file.type.indexOf('image/') === 0 && ext !== 'svg')) {
        const dataUrl = await readFileAsDataURL(file);
        const img = await loadImageEl(dataUrl);
        if (token !== state.loadToken) return;
        await setDoc({
          type: 'image', fileName: file.name, fileSize: file.size, ext: ext,
          image: { dataUrl: dataUrl, width: img.naturalWidth, height: img.naturalHeight },
          pages: [{ title: '이미지', sigs: [] }]
        });
        showToast('이미지 열기 완료: ' + file.name + ' (보기 전용)');
        return;
      }
      // 구형 바이너리
      if (LEGACY_EXTS.indexOf(ext) >= 0) {
        if (token !== state.loadToken) return;
        showNotice('📦', '구형 바이너리 포맷은 변환이 필요해요', LEGACY_MSG, file.name);
        showToast('구형 포맷(.hwp/.doc/.ppt)은 바로 열 수 없어요. 안내를 확인해 주세요.', 3200);
        return;
      }
      const buf = await file.arrayBuffer();
      if (token !== state.loadToken) return;

      if (['xlsx', 'xls', 'csv'].indexOf(ext) >= 0) {
        const res = window.INGParsers.parseWorkbook(buf, file.name, ext, window.XLSX);
        if (token !== state.loadToken) return;
        await setDoc({
          type: 'excel', fileName: file.name, fileSize: file.size, ext: ext,
          pages: res.pages.map(function (p) { p.sigs = []; return p; }),
          sheetNames: res.sheetNames
        });
        showToast('엑셀 열기 완료: ' + res.sheetNames.length + '개 시트');
        return;
      }
      if (ext === 'docx') {
        const res = await window.INGParsers.parseDocx(buf, window.mammoth);
        if (token !== state.loadToken) return;
        await setDoc({
          type: 'docx', fileName: file.name, fileSize: file.size, ext: ext,
          pages: [{ title: '문서', html: res.html, sigs: [] }]
        });
        showToast('워드 문서 열기 완료: ' + file.name);
        return;
      }
      if (ext === 'hwpx') {
        const res = await window.INGParsers.parseHwpx(buf, window.JSZip);
        if (token !== state.loadToken) return;
        await setDoc({
          type: 'hwpx', fileName: file.name, fileSize: file.size, ext: ext,
          pages: res.pages.map(function (p) { p.sigs = []; return p; })
        });
        showToast('한글 문서 열기 완료: ' + file.name);
        return;
      }
      if (ext === 'pptx') {
        const res = await window.INGParsers.parsePptx(buf, window.JSZip);
        if (token !== state.loadToken) return;
        await setDoc({
          type: 'pptx', fileName: file.name, fileSize: file.size, ext: ext,
          pages: res.pages.map(function (p) { p.sigs = []; return p; }),
          slideW: res.slideW, slideH: res.slideH
        });
        showToast('파워포인트 열기 완료: 슬라이드 ' + res.pages.length + '장');
        return;
      }
      if (ext === 'pdf') {
        await loadPdfFile(file, buf, null, token);
        return;
      }
      // 그 외 지원하지 않는 형식
      showNotice('❓', '지원하지 않는 파일 형식이에요',
        '잉뷰어는 아래 형식을 지원합니다.\n• 한글 .hwpx  • 엑셀 .xlsx/.xls/.csv  • 파워포인트 .pptx  • 워드 .docx  • PDF .pdf  • 이미지 .jpg/.png/.webp/.gif/.bmp',
        file.name);
    } catch (err) {
      if (token !== state.loadToken) return;
      console.warn('[잉뷰어] 파일 열기 실패:', (err && err.message) || err);
      showNotice('⚠️', '문서를 열지 못했어요',
        (err && err.message ? err.message : '파일이 손상되었거나 해석할 수 없는 형식입니다.') + '\n다른 파일로 다시 시도해 주세요.',
        file.name);
    }
  }

  function readFileAsDataURL(file) {
    return new Promise(function (resolve, reject) {
      const fr = new FileReader();
      fr.onload = function () { resolve(fr.result); };
      fr.onerror = function () { reject(new Error('파일을 읽지 못했습니다.')); };
      fr.readAsDataURL(file);
    });
  }
  function loadImageEl(src) {
    return new Promise(function (resolve, reject) {
      const img = new Image();
      img.onload = function () { resolve(img); };
      img.onerror = function () { reject(new Error('이미지를 표시할 수 없습니다. 지원하지 않는 이미지 형식이거나 파일이 손상되었어요.')); };
      img.src = src;
    });
  }

  /* ---------- PDF ---------- */
  function setupPdfWorker() {
    if (window.pdfjsLib) {
      window.pdfjsLib.GlobalWorkerOptions.workerSrc = VENDOR + 'pdfjs/pdf.worker.min.js';
    }
  }
  function makePdfTask(buf, password) {
    setupPdfWorker();
    const params = {
      data: new Uint8Array(buf.slice(0)),
      cMapUrl: VENDOR + 'pdfjs/cmaps/',
      cMapPacked: true,
      standardFontDataUrl: VENDOR + 'pdfjs/standard_fonts/',
      useSystemFonts: true
    };
    if (password) params.password = password;
    return window.pdfjsLib.getDocument(params);
  }
  async function loadPdfFile(file, buf, password, token) {
    let pdf;
    try {
      const task = makePdfTask(buf, password);
      pdf = await task.promise;
    } catch (err) {
      if (err && (err.name === 'PasswordException' || err.code === 1)) {
        if (token != null && token !== state.loadToken) return;
        hideLoadingState();
        promptPdfPassword(file, buf, err, token);
        return;
      }
      throw new Error(err && err.message ? ('PDF를 열지 못했습니다. ' + err.message) : 'PDF 파일이 손상되었거나 암호로 보호되어 있습니다.');
    }
    if (token != null && token !== state.loadToken) { try { pdf.destroy(); } catch (e) {} return; }
    const pages = [];
    for (let i = 0; i < pdf.numPages; i++) {
      pages.push({ title: '페이지 ' + (i + 1), sigs: [], _canvasEl: null, _landscape: false });
    }
    await setDoc({
      type: 'pdf', fileName: file.name, fileSize: file.size, ext: 'pdf',
      pdf: pdf, pages: pages
    });
    showToast('PDF 열기 완료: ' + pdf.numPages + '페이지');
  }
  function promptPdfPassword(file, buf, err, token) {
    state.pdfPending = { file: file, buf: buf };
    const wrong = err && (err.code === 2 || /incorrect|password/i.test(err.message || ''));
    showModal({
      icon: '🔒',
      title: '암호가 걸린 PDF예요',
      msg: (wrong ? '<span style="color:#B91C1C;font-weight:700;">암호가 올바르지 않아요. 다시 입력해 주세요.</span><br>' : '') + '이 PDF를 열려면 암호를 입력해 주세요. 암호는 브라우저 안에서만 사용되고 어디에도 저장되지 않아요.',
      extraHtml: '<input type="password" class="text-input modal-input" id="pdfPwdInput" placeholder="PDF 암호 입력" autocomplete="off">',
      actions: [
        {
          label: '열기', cls: 'btn btn-primary', onClick: function () {
            const input = $('pdfPwdInput');
            const pwd = input ? input.value : '';
            if (!pwd) { if (input) input.focus(); return; }
            const pending = state.pdfPending;
            hideModal();
            if (!pending) return;
            const t2 = ++state.loadToken;
            showLoadingState('"' + pending.file.name + '" 여는 중…');
            loadPdfFile(pending.file, pending.buf, pwd, t2).catch(function (e2) {
              if (e2 && (e2.name === 'PasswordException' || e2.code === 1)) {
                hideLoadingState();
                promptPdfPassword(pending.file, pending.buf, { code: 2, message: 'Incorrect password' }, t2);
              } else {
                console.error(e2);
                showNotice('⚠️', 'PDF를 열지 못했어요', (e2 && e2.message) || 'PDF 파일을 해석할 수 없습니다.', pending.file.name);
              }
            });
          }
        },
        {
          label: '취소', cls: 'btn', onClick: function () {
            hideModal();
            restoreActiveView();
          }
        }
      ]
    });
    const input = $('pdfPwdInput');
    if (input) {
      input.focus();
      input.addEventListener('keydown', function (e) {
        if (e.key === 'Enter') {
          const btn = els.modalActions.querySelector('.btn-primary');
          if (btn) btn.click();
        }
      });
    }
  }

  /* ---------- 문서 세팅 (새 탭으로 추가 + 활성화) ---------- */
  async function setDoc(doc) {
    if (state.doc) {
      const wasEditing = settleEditing(null);
      if (wasEditing) clearDrafts();
      cancelPlacement();
    }
    const tab = { id: 'tab_' + (++tabSeq), doc: doc, page: 0, zoom: 100, scrollTop: 0, scrollLeft: 0 };
    tabs.push(tab);
    activeTabId = tab.id;
    state.doc = doc;
    state.mode = doc.type;
    state.page = 0;
    state.zoom = 100;
    state.editingId = null;
    hideLoadingState();
    renderTabsBar();
    applyModeUI();
    if (isMobileSheet()) setSheetCollapsed(true); // 새 문서는 모바일에서 접힌 상태(하단 한 줄 바)로 시작
    buildSidebar();
    updateSubbar();
    updateNav();
    await renderPage(0);
    els.canvasArea.scrollTop = 0;
    els.canvasArea.scrollLeft = 0;
  }

  /* ---------- 탭 전환 ---------- */
  async function activateTab(id) {
    const tab = tabs[tabIndexById(id)];
    if (!tab) return;
    if (id === activeTabId && state.doc === tab.doc) { renderTabsBar(); return; }
    if (state.exporting) { showToast('저장이 끝난 뒤에 탭을 옮길 수 있어요.'); return; }
    closeSaveMenu();
    cancelPlacement();
    const cameFromNonDoc = DOC_TYPES.indexOf(state.mode) < 0;
    const wasEditing = settleEditing(null);
    if (wasEditing) clearDrafts();
    saveViewToActiveTab();
    activeTabId = tab.id;
    state.doc = tab.doc;
    state.mode = tab.doc.type;
    state.page = clamp(tab.page || 0, 0, tab.doc.pages.length - 1);
    state.zoom = tab.zoom || 100;
    state.editingId = null;
    hideLoadingState();
    renderTabsBar();
    applyModeUI();
    if (cameFromNonDoc && isMobileSheet()) setSheetCollapsed(true);
    buildSidebar();
    updateSubbar();
    updateNav();
    await renderPage(state.page);
    await nextFrame();
    els.canvasArea.scrollTop = tab.scrollTop || 0;
    els.canvasArea.scrollLeft = tab.scrollLeft || 0;
  }

  function cleanupDoc(doc) {
    if (!doc) return;
    if (doc.type === 'pdf' && doc.pdf) {
      try { const p = doc.pdf.destroy(); if (p && p.catch) p.catch(function () {}); } catch (e) { /* ignore */ }
    }
    if (doc.image && doc.image.dataUrl && doc.image.dataUrl.indexOf('blob:') === 0) {
      try { URL.revokeObjectURL(doc.image.dataUrl); } catch (e) { /* ignore */ }
    }
    if (doc.pages) {
      doc.pages.forEach(function (p) {
        if (!p) return;
        if (p._task) { try { p._task.cancel(); } catch (e) { /* ignore */ } }
        if (p._canvasEl) { p._canvasEl.width = 0; p._canvasEl.height = 0; }
        p._canvasEl = null; p._task = null;
        p.sigs = [];
      });
    }
    doc.pages = [];
  }

  // 탭 닫기: 서명이 있으면 확인 후 닫고, 활성 탭이면 인접 탭으로 이동, 마지막 탭이면 빈 화면으로.
  function closeTab(id) {
    const idx = tabIndexById(id);
    if (idx < 0) return;
    if (state.exporting) { showToast('저장이 끝난 뒤에 문서를 닫을 수 있어요.'); return; }
    const tab = tabs[idx];
    if (id === activeTabId) saveViewToActiveTab();
    const sigs = countDocSigs(tab.doc);
    if (sigs > 0) {
      // 브라우저 기본 confirm() 은 피클 미니앱 웹뷰에서 차단되므로 페이지 내 커스텀 모달로 확인
      openConfirmModal({
        icon: '🗂️', title: '문서 닫기',
        msg: '배치한 서명이 있습니다. 현재 문서를 닫을까요?',
        okLabel: '닫기', cancelLabel: '취소'
      }).then(function (ok) {
        if (!ok) return;
        if (tabIndexById(id) < 0) return;
        doCloseTab(id);
      });
      return;
    }
    doCloseTab(id);
  }

  function doCloseTab(id) {
    const idx = tabIndexById(id);
    if (idx < 0) return;
    const tab = tabs[idx];
    const isActive = id === activeTabId;
    if (isActive) saveViewToActiveTab();
    cleanupDoc(tab.doc);
    tabs.splice(idx, 1);
    els.fileInput.value = '';
    if (!isActive) { renderTabsBar(); return; }
    // 활성 탭이 닫힘 → 남은 인접 탭(오른쪽 우선, 없으면 왼쪽)으로 이동
    cancelPlacement();
    clearDrafts(); // 편집 중인 서명·서명 패드(캔버스)·타이핑 입력 초기화
    activeTabId = null;
    state.doc = null;
    state.editingId = null;
    hideLoadingState();
    const next = tabs[idx] || tabs[idx - 1] || null;
    if (next) {
      activateTab(next.id);
    } else {
      showEmptyView();
    }
    showToast(next ? ('문서를 닫았어요. 로 ' + next.doc.fileName) : '문서를 닫았어요.');
  }

  function closeActiveTab() {
    if (activeTabId) closeTab(activeTabId);
  }

  // 모든 탭이 닫혔을 때 처음의 빈 화면으로 완전 초기화
  function showEmptyView() {
    state.loadToken++;
    cancelPlacement();
    closeSaveMenu();
    hideModal();
    hideLoadingState();
    activeTabId = null;
    state.doc = null;
    state.mode = 'empty';
    state.page = 0;
    state.zoom = 100;
    state.editingId = null;
    els.docBody.innerHTML = '';
    els.sigLayer.innerHTML = '';
    els.sigLayer.style.display = '';
    els.thumbList.innerHTML = '';
    els.paperStage.classList.add('hidden');
    els.paperStage.style.width = '';
    els.paperStage.style.height = '';
    els.docPaper.className = 'paper';
    els.docPaper.style.maxWidth = '';
    els.docPaper.style.transform = '';
    els.docPaper.style.margin = '';
    els.docPaper.style.removeProperty('--slide-w');
    els.docPaper.style.removeProperty('--slide-h');
    els.canvasArea.scrollTop = 0;
    els.canvasArea.scrollLeft = 0;
    els.subTabs.innerHTML = DEFAULT_SUBBAR_HTML;
    updateSigCount();
    els.fileInput.value = '';
    clearDrafts();
    renderTabsBar();
    applyModeUI();
    updateNav();
    els.zoomLabel.textContent = '100%';
  }

  // PDF 암호 입력 취소 등 로딩 화면 뒤로 돌아갈 때 현재 보던 화면 복원
  async function restoreActiveView() {
    if (state.doc) {
      applyModeUI();
      await renderPage(state.page);
      const t = activeTab();
      if (t) {
        await nextFrame();
        els.canvasArea.scrollTop = t.scrollTop || 0;
        els.canvasArea.scrollLeft = t.scrollLeft || 0;
      }
    } else {
      hideLoadingState();
      applyModeUI();
      updateNav();
    }
  }

  function applyModeUI() {
    const mode = state.mode;
    const isDoc = isDocMode();
    const hasFile = !!state.doc;
    const multi = hasFile && isDoc && state.doc.pages.length > 1;

    els.workspace.classList.remove('no-panel', 'no-sidebar', 'no-file');
    if (!hasFile) {
      els.workspace.classList.add('no-file');
    } else {
      if (!isDoc) els.workspace.classList.add('no-panel');
      if (!multi) els.workspace.classList.add('no-sidebar');
    }
    els.sidebarLeft.classList.toggle('hidden', !multi);
    els.panelRight.classList.toggle('hidden', !isDoc);
    els.saveWrap.classList.toggle('hidden', !isDoc);
    els.headerSignBtn.classList.toggle('hidden', !isDoc);
    els.closeDocBtn.classList.toggle('hidden', !hasFile);
    els.emptyState.classList.toggle('hidden', mode !== 'empty');
    els.noticeCard.classList.toggle('hidden', mode !== 'notice');
    els.paperStage.classList.toggle('hidden', !hasFile);
    els.placeBanner.classList.toggle('banner-hidden', !isDoc);
    if (!isDoc) {
      cancelPlacement();
      els.docPaper.classList.remove('placing-cursor');
    }
    // 서명 패널이 보이게 되면 패드 캔버스 크기 갱신
    if (isDoc && !els.panelRight.classList.contains('hidden')) {
      requestAnimationFrame(function () { resizePad(); });
    }
  }

  function modeLabel(type) {
    return ({ excel: '📊 엑셀', docx: '📝 워드', hwpx: '📄 한글', pptx: '📑 파워포인트', pdf: '📕 PDF', image: '🖼️ 이미지' })[type] || '문서';
  }

  /* ---------- 사이드바(페이지/시트/슬라이드 목록) ---------- */
  function buildSidebar() {
    const doc = state.doc;
    if (!doc || !isDocMode() || doc.pages.length < 2) { els.thumbList.innerHTML = ''; return; }
    const type = doc.type;
    els.sideLabel.textContent = type === 'excel' ? '시트' : (type === 'pptx' ? '슬라이드' : '페이지');
    els.sideCount.textContent = type === 'excel' ? (doc.pages.length + '개') : (doc.pages.length + '장');
    els.thumbList.innerHTML = '';

    doc.pages.forEach(function (p, i) {
      const item = document.createElement('div');
      item.className = 'thumb-item' + (i === state.page ? ' active' : '');
      item.dataset.idx = String(i);
      if (type === 'excel') {
        item.innerHTML = '<div class="thumb-paper" style="align-items:center;justify-content:center;"><div class="thumb-sheet-icon">📊</div></div>'
          + '<div class="thumb-num">' + escapeHtml(p.title) + '</div>';
      } else if (type === 'pdf') {
        item.innerHTML = '<div class="thumb-paper" style="padding:0;height:auto;min-height:96px;"><canvas class="thumb-canvas" data-thumb="' + i + '"></canvas></div>'
          + '<div class="thumb-num">' + (i + 1) + ' 페이지</div>';
      } else if (type === 'pptx') {
        item.innerHTML = '<div class="thumb-slide-clip" data-pptthumb="' + i + '"></div><div class="thumb-num">' + (i + 1) + ' 슬라이드</div>';
      } else {
        item.innerHTML = '<div class="thumb-paper"><div class="sk-line title"></div><div class="sk-line"></div><div class="sk-line"></div><div class="sk-line short"></div><div class="sk-line"></div><div class="sk-line short"></div></div>'
          + '<div class="thumb-num">' + (i + 1) + ' 페이지</div>';
      }
      item.addEventListener('click', function () { goToPage(i); });
      els.thumbList.appendChild(item);

      if (type === 'pptx') {
        const clip = item.querySelector('[data-pptthumb]');
        if (clip) {
          const w = clip.clientWidth || 148;
          const k = w / doc.slideW;
          clip.style.height = Math.round(doc.slideH * k) + 'px';
          const inner = document.createElement('div');
          inner.className = 'thumb-slide-scale';
          inner.style.transform = 'scale(' + k + ')';
          inner.innerHTML = p.html;
          clip.appendChild(inner);
        }
      }
    });

    if (type === 'pdf') {
      const docRef = doc;
      (async function () {
        const maxThumbs = Math.min(docRef.pages.length, 40);
        for (let i = 0; i < maxThumbs; i++) {
          if (state.doc !== docRef) return;
          const cv = els.thumbList.querySelector('canvas[data-thumb="' + i + '"]');
          if (!cv) continue;
          try {
            const pg = await docRef.pdf.getPage(i + 1);
            if (state.doc !== docRef) return;
            const vp1 = pg.getViewport({ scale: 1 });
            const scale = 148 / vp1.width;
            const vp = pg.getViewport({ scale: scale * 1.5 });
            cv.width = Math.round(vp.width); cv.height = Math.round(vp.height);
            const ctx = cv.getContext('2d');
            ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, cv.width, cv.height);
            await pg.render({ canvasContext: ctx, viewport: vp }).promise;
          } catch (e) { /* 썸네일 실패는 무시 */ }
          await new Promise(function (r) { setTimeout(r, 0); });
        }
      })();
    }
  }

  function updateThumbActive() {
    const items = els.thumbList.querySelectorAll('.thumb-item');
    for (let i = 0; i < items.length; i++) {
      items[i].classList.toggle('active', Number(items[i].dataset.idx) === state.page);
    }
  }

  /* ---------- 서브바 ---------- */
  function updateSubbar() {
    const doc = state.doc;
    if (!doc) {
      if (state.mode !== 'notice') els.subTabs.innerHTML = DEFAULT_SUBBAR_HTML;
      return;
    }
    let html = '<span class="doc-tab static active file-chip" title="' + escapeAttr(doc.fileName) + '">' + modeLabel(doc.type) + ' · ' + escapeHtml(doc.fileName) + '</span>';
    if (doc.type === 'excel') {
      doc.pages.forEach(function (p, i) {
        html += '<button type="button" class="doc-tab' + (i === state.page ? ' active' : '') + '" data-sheet="' + i + '">🧾 ' + escapeHtml(p.title) + '</button>';
      });
    } else if (doc.type === 'pdf') {
      html += '<span class="doc-tab static">페이지 ' + (state.page + 1) + ' / ' + doc.pages.length + '</span>';
    } else if (doc.type === 'pptx') {
      html += '<span class="doc-tab static">슬라이드 ' + (state.page + 1) + ' / ' + doc.pages.length + '</span>';
    } else if (doc.type === 'hwpx') {
      html += '<span class="doc-tab static">' + (doc.pages.length > 1 ? ('구역 ' + (state.page + 1) + ' / ' + doc.pages.length) : '한글 문서') + '</span>';
    } else if (doc.type === 'docx') {
      html += '<span class="doc-tab static">워드 문서</span>';
    } else if (doc.type === 'image') {
      html += '<span class="doc-tab static">' + doc.image.width + ' × ' + doc.image.height + ' px</span>';
    }
    if (doc.type !== 'image') html += '<span class="doc-tab static">' + formatSize(doc.fileSize) + '</span>';
    els.subTabs.innerHTML = html;
    const sheetBtns = els.subTabs.querySelectorAll('[data-sheet]');
    for (let i = 0; i < sheetBtns.length; i++) {
      sheetBtns[i].addEventListener('click', function () { goToPage(Number(sheetBtns[i].dataset.sheet)); });
    }
  }

  function updateNav() {
    const has = !!state.doc && state.doc.pages.length > 0;
    const total = has ? state.doc.pages.length : 0;
    els.pageLabel.textContent = has ? ((state.page + 1) + ' / ' + total) : '- / -';
    const multi = has && total > 1 && isDocMode();
    els.pagePill.classList.toggle('disabled', !multi);
    els.prevPageBtn.disabled = !multi || state.page <= 0;
    els.nextPageBtn.disabled = !multi || state.page >= total - 1;
    els.zoomPill.classList.toggle('disabled', !has);
    els.zoomLabel.textContent = state.zoom + '%';
  }

  /* ---------- 페이지 렌더링 ---------- */
  async function goToPage(idx) {
    if (!state.doc) return;
    idx = clamp(idx, 0, state.doc.pages.length - 1);
    if (idx === state.page) return;
    await renderPage(idx);
  }
  function changePage(delta) {
    if (!state.doc) return;
    goToPage(state.page + delta);
  }

  async function renderPage(idx) {
    const doc = state.doc;
    if (!doc) return;
    idx = clamp(idx, 0, doc.pages.length - 1);
    const wasEditing = settleEditing(null);
    if (wasEditing) clearDrafts();
    cancelPlacement();
    state.page = idx;
    state.editingId = null;
    updateNav();
    updateSubbar();
    updateThumbActive();
    const page = doc.pages[idx];
    const paper = els.docPaper;
    paper.className = 'paper ' + (doc.type === 'image' ? 'image-mode' : doc.type);
    paper.style.maxWidth = '';
    els.paperStage.classList.remove('hidden');
    els.canvasArea.scrollTop = 0;
    els.canvasArea.scrollLeft = 0;

    if (doc.type === 'image') {
      els.sigLayer.innerHTML = '';
      els.sigLayer.style.display = 'none';
      els.docBody.innerHTML = '<img src="' + doc.image.dataUrl + '" alt="' + escapeAttr(doc.fileName) + '" draggable="false">';
      paper.style.maxWidth = Math.min(1100, Math.max(220, doc.image.width + 32)) + 'px';
      await afterBodyRendered();
      return;
    }
    els.sigLayer.style.display = '';

    if (doc.type === 'pdf') {
      await renderPdfInto(idx);
      renderSigLayer();
      applyZoom();
      return;
    }

    if (doc.type === 'pptx') {
      els.docBody.innerHTML = '<div class="slide-box">' + page.html + '</div>';
      resetSlideBox(doc);
      fitSlide();
      renderSigLayer();
      await afterBodyRendered();
      return;
    }

    // excel / docx / hwpx
    if (doc.type === 'excel') {
      els.docBody.innerHTML = page.html;
    } else if (doc.type === 'docx') {
      els.docBody.innerHTML = '<span class="doc-badge">📝 워드 문서 · ' + escapeHtml(doc.fileName) + ' (' + formatSize(doc.fileSize) + ')</span>'
        + '<div class="docx-body">' + page.html + '</div>';
    } else if (doc.type === 'hwpx') {
      els.docBody.innerHTML = '<span class="doc-badge">📄 한글 문서 · ' + escapeHtml(doc.fileName) + ' (' + formatSize(doc.fileSize) + ')</span>'
        + '<div class="hwpx-body">' + page.html + '</div>';
    }
    renderSigLayer();
    await afterBodyRendered();
  }

  async function afterBodyRendered() {
    applyZoom();
    // 문서 안 이미지가 늦게 로드되면 높이가 달라지므로 다시 맞춤
    const imgs = els.docBody.querySelectorAll('img');
    for (let i = 0; i < imgs.length; i++) {
      const img = imgs[i];
      if (!img.complete) {
        img.addEventListener('load', function () { applyZoom(); }, { once: true });
        img.addEventListener('error', function () { applyZoom(); }, { once: true });
      }
    }
    await nextFrame();
    applyZoom();
  }

  function resetSlideBox(doc) {
    const paper = els.docPaper;
    paper.style.setProperty('--slide-w', doc.slideW + 'px');
    paper.style.setProperty('--slide-h', doc.slideH + 'px');
  }

  function fitSlide() {
    const doc = state.doc;
    if (!doc || doc.type !== 'pptx') return;
    const paper = els.docPaper;
    resetSlideBox(doc);
    const box = els.docBody.querySelector('.slide-box');
    const slide = els.docBody.querySelector('.pptx-slide');
    if (!box || !slide) return;
    const cs = getComputedStyle(els.canvasArea);
    const paperCs = getComputedStyle(paper);
    const padX = (parseFloat(cs.paddingLeft) || 0) + (parseFloat(cs.paddingRight) || 0);
    const paperPad = (parseFloat(paperCs.paddingLeft) || 0) + (parseFloat(paperCs.paddingRight) || 0);
    const avail = Math.max(240, els.canvasArea.clientWidth - padX - paperPad - 8);
    const k = Math.min(1, avail / doc.slideW);
    box.style.width = (doc.slideW * k) + 'px';
    box.style.height = (doc.slideH * k) + 'px';
    slide.style.transform = 'scale(' + k + ')';
  }

  async function renderPdfInto(idx) {
    const doc = state.doc;
    const page = doc.pages[idx];
    const paper = els.docPaper;
    paper.classList.add('pdf');
    if (page._landscape) paper.classList.add('landscape');
    if (page._canvasEl) {
      els.docBody.innerHTML = '';
      els.docBody.appendChild(page._canvasEl);
      applyZoom();
      return;
    }
    els.docBody.innerHTML = '<div class="pdf-loading"><div class="spinner"></div>PDF 페이지를 불러오는 중…</div>';
    try {
      const pg = await doc.pdf.getPage(idx + 1);
      if (state.doc !== doc) return;
      const vp1 = pg.getViewport({ scale: 1 });
      const isLandscape = vp1.width > vp1.height;
      page._landscape = isLandscape;
      const cssW = isLandscape ? 1020 : 760;
      const dpr = window.devicePixelRatio || 1;
      let renderScale = (cssW * clamp(Math.max(dpr * 1.5, 2), 2, 3)) / vp1.width;
      const pxW = vp1.width * renderScale, pxH = vp1.height * renderScale;
      const MAXPX = 12e6;
      if (pxW * pxH > MAXPX) renderScale *= Math.sqrt(MAXPX / (pxW * pxH));
      const vp = pg.getViewport({ scale: renderScale });
      const canvas = document.createElement('canvas');
      canvas.width = Math.round(vp.width);
      canvas.height = Math.round(vp.height);
      const ctx = canvas.getContext('2d', { alpha: false });
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      const task = pg.render({ canvasContext: ctx, viewport: vp });
      page._task = task;
      await task.promise;
      if (state.doc !== doc) return;
      page._canvasEl = canvas;
      if (state.page === idx) {
        paper.classList.add('pdf');
        paper.classList.toggle('landscape', isLandscape);
        els.docBody.innerHTML = '';
        els.docBody.appendChild(canvas);
        applyZoom();
      }
    } catch (err) {
      console.error('[잉뷰어] PDF 페이지 렌더 실패', err);
      if (state.doc === doc && state.page === idx) {
        els.docBody.innerHTML = '<div class="pdf-loading">PDF 페이지를 표시하지 못했어요.<br>' + escapeHtml((err && err.message) || '') + '</div>';
      }
    }
  }

  /* ---------- 확대 / 축소 ---------- */
  function applyZoom() {
    if (!state.doc) return;
    const paper = els.docPaper;
    const z = state.zoom / 100;
    // 1) 자연 크기 측정 (스테이지를 비우고 가운데 정렬)
    paper.style.transform = 'none';
    paper.style.margin = '0 auto';
    els.paperStage.style.width = '';
    els.paperStage.style.height = '';
    const w = paper.offsetWidth, h = paper.offsetHeight;
    if (!w || !h) { els.zoomLabel.textContent = state.zoom + '%'; return; }
    // 2) 확대 배율 적용 후 스테이지 크기를 시각 크기와 같게
    paper.style.margin = '0';
    paper.style.transform = 'scale(' + z + ')';
    els.paperStage.style.width = Math.ceil(w * z) + 'px';
    els.paperStage.style.height = Math.ceil(h * z) + 'px';
    els.zoomLabel.textContent = state.zoom + '%';
  }

  function setZoom(v) {
    if (!state.doc) return;
    const isImg = state.mode === 'image';
    const min = isImg ? 25 : 50;
    const max = isImg ? 400 : 200;
    v = clamp(Math.round(v), min, max);
    if (v === state.zoom) return;
    state.zoom = v;
    applyZoom();
  }
  function stepZoom(dir) {
    if (!state.doc) return;
    const step = state.mode === 'image' ? 25 : 10;
    setZoom(state.zoom + dir * step);
  }
  els.zoomInBtn.addEventListener('click', function () { stepZoom(1); });
  els.zoomOutBtn.addEventListener('click', function () { stepZoom(-1); });
  els.zoomLabel.addEventListener('click', function () { setZoom(100); });
  els.prevPageBtn.addEventListener('click', function () { changePage(-1); });
  els.nextPageBtn.addEventListener('click', function () { changePage(1); });

  let resizeTimer = null;
  window.addEventListener('resize', function () {
    if (!state.doc) return;
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(function () {
      if (!state.doc) return;
      if (state.mode === 'pptx') fitSlide();
      applyZoom();
      if (isDocMode()) resizePad();
    }, 120);
  });

  /* ---------- 서명 패드 (손글씨) ---------- */
  function resizePad() {
    const r = els.padWrap.getBoundingClientRect();
    if (!r.width || !r.height) return;
    pad.dpr = Math.min(3, window.devicePixelRatio || 1);
    padCanvas.width = Math.round(r.width * pad.dpr);
    padCanvas.height = Math.round(r.height * pad.dpr);
    redrawPad();
  }
  function redrawPad() {
    const r = padCanvas.getBoundingClientRect();
    if (!r.width || !r.height) return;
    padCtx.setTransform(pad.dpr, 0, 0, pad.dpr, 0, 0);
    padCtx.clearRect(0, 0, r.width, r.height);
    padCtx.lineCap = 'round';
    padCtx.lineJoin = 'round';
    pad.strokes.forEach(function (s) {
      if (!s.pts.length) return;
      padCtx.strokeStyle = s.color;
      padCtx.fillStyle = s.color;
      padCtx.lineWidth = s.w;
      if (s.pts.length === 1) {
        padCtx.beginPath();
        padCtx.arc(s.pts[0].x * r.width, s.pts[0].y * r.height, s.w / 2, 0, Math.PI * 2);
        padCtx.fill();
        return;
      }
      padCtx.beginPath();
      padCtx.moveTo(s.pts[0].x * r.width, s.pts[0].y * r.height);
      for (let i = 1; i < s.pts.length; i++) padCtx.lineTo(s.pts[i].x * r.width, s.pts[i].y * r.height);
      padCtx.stroke();
    });
    els.padHint.style.display = pad.strokes.length ? 'none' : 'flex';
  }
  function padPos(e) {
    const r = padCanvas.getBoundingClientRect();
    return { x: clamp((e.clientX - r.left) / r.width, 0, 1), y: clamp((e.clientY - r.top) / r.height, 0, 1) };
  }
  padCanvas.addEventListener('pointerdown', function (e) {
    if (!isDocMode()) return;
    if (e.pointerType === 'mouse' && e.button !== 0) return;
    e.preventDefault();
    try { padCanvas.setPointerCapture(e.pointerId); } catch (err) { /* ignore */ }
    pad.cur = { color: state.currentColor, w: 3, pts: [padPos(e)] };
    pad.strokes.push(pad.cur);
    redrawPad();
  });
  padCanvas.addEventListener('pointermove', function (e) {
    if (!pad.cur) return;
    e.preventDefault();
    const p = padPos(e);
    const last = pad.cur.pts[pad.cur.pts.length - 1];
    const dx = (p.x - last.x) * padCanvas.clientWidth, dy = (p.y - last.y) * padCanvas.clientHeight;
    if (dx * dx + dy * dy < 1.4) return;
    pad.cur.pts.push(p);
    redrawPad();
  });
  function endPadStroke() { pad.cur = null; }
  padCanvas.addEventListener('pointerup', endPadStroke);
  padCanvas.addEventListener('pointercancel', endPadStroke);
  padCanvas.addEventListener('lostpointercapture', endPadStroke);

  function clearPad() {
    pad.strokes = [];
    pad.cur = null;
    redrawPad();
  }
  function hasDrawn() {
    return pad.strokes.some(function (s) { return s.pts.length > 0; });
  }
  function clearDrafts() {
    clearPad();
    els.typeInput.value = '';
  }

  function makeHandSignature() {
    const r = padCanvas.getBoundingClientRect();
    if (!r.width || !r.height || !hasDrawn()) return null;
    let minX = 1, minY = 1, maxX = 0, maxY = 0;
    pad.strokes.forEach(function (s) {
      s.pts.forEach(function (p) {
        if (p.x < minX) minX = p.x;
        if (p.x > maxX) maxX = p.x;
        if (p.y < minY) minY = p.y;
        if (p.y > maxY) maxY = p.y;
      });
    });
    const padN = 0.035;
    minX = clamp(minX - padN, 0, 1); minY = clamp(minY - padN, 0, 1);
    maxX = clamp(maxX + padN, 0, 1); maxY = clamp(maxY + padN, 0, 1);
    const cw = Math.max(0.14, maxX - minX), ch = Math.max(0.14, maxY - minY);
    const cropW = cw * r.width, cropH = ch * r.height;
    const outH = 144;
    let outW = Math.round(outH * (cropW / cropH));
    outW = clamp(outW, 30, 1600);
    const c = document.createElement('canvas');
    c.width = outW; c.height = outH;
    const cx = c.getContext('2d');
    cx.lineCap = 'round';
    cx.lineJoin = 'round';
    pad.strokes.forEach(function (s) {
      cx.strokeStyle = s.color;
      cx.fillStyle = s.color;
      cx.lineWidth = Math.max(1.5, s.w * (outH / cropH));
      const pts = s.pts.map(function (p) {
        return { x: ((p.x - minX) / cw) * outW, y: ((p.y - minY) / ch) * outH };
      });
      if (pts.length === 1) {
        cx.beginPath();
        cx.arc(pts[0].x, pts[0].y, cx.lineWidth / 2, 0, Math.PI * 2);
        cx.fill();
        return;
      }
      cx.beginPath();
      cx.moveTo(pts[0].x, pts[0].y);
      for (let i = 1; i < pts.length; i++) cx.lineTo(pts[i].x, pts[i].y);
      cx.stroke();
    });
    return { src: c.toDataURL('image/png'), aspect: outW / outH };
  }
  function handBaseHeight(aspect) {
    let baseH = 46, baseW = 46 * aspect;
    if (baseW > 190) { baseW = 190; baseH = baseW / aspect; }
    if (baseH > 64) baseH = 64;
    if (baseH < 16) baseH = 16;
    return baseH;
  }

  /* ---------- 서명 만들기 · 위치 찍기 ---------- */
  function switchMode(mode) {
    state.currentMode = mode;
    els.tabHand.classList.toggle('active', mode === 'hand');
    els.tabType.classList.toggle('active', mode === 'type');
    els.handWrap.classList.toggle('hidden', mode !== 'hand');
    els.typeWrap.classList.toggle('active', mode === 'type');
  }
  els.tabHand.addEventListener('click', function () { switchMode('hand'); });
  els.tabType.addEventListener('click', function () { switchMode('type'); });

  els.fontOpts.forEach(function (btn) {
    btn.addEventListener('click', function () {
      state.currentFont = btn.dataset.font;
      els.fontOpts.forEach(function (b) { b.classList.toggle('active', b === btn); });
    });
  });
  els.colorDots.forEach(function (dot) {
    dot.addEventListener('click', function () {
      state.currentColor = dot.dataset.color;
      els.colorDots.forEach(function (d) { d.classList.toggle('active', d.dataset.color === state.currentColor); });
    });
  });
  els.clearPadBtn.addEventListener('click', function () { clearPad(); });
  els.typeInput.addEventListener('keydown', function (e) {
    if (e.key === 'Enter') { e.preventDefault(); armPlacement('type'); }
  });

  function armPlacement(mode) {
    if (!state.doc) { showToast('먼저 파일을 열어주세요.'); return; }
    if (!isDocMode()) { showToast('이미지 보기 전용 모드에서는 서명을 넣을 수 없어요.'); return; }
    if (state.exporting) return;
    if (mode === 'hand') {
      if (!hasDrawn()) { showToast('먼저 패드에 손글씨 서명을 그려주세요!'); return; }
    } else {
      if (!els.typeInput.value.trim()) { showToast('먼저 서명할 이름을 입력해주세요!'); return; }
    }
    state.currentMode = mode;
    state.placing = true;
    els.docPaper.classList.add('placing-cursor');
    els.placeBanner.classList.add('show');
    els.headerSignBtn.classList.add('placing');
    if (isMobileSheet()) setSheetCollapsed(true); // 모바일: 위치 찍는 동안 시트를 내려 문서 전체를 보며 터치
    showToast('이제 문서 위 원하는 곳을 클릭/터치하세요!');
  }
  function cancelPlacement(reopenSheet) {
    state.placing = false;
    els.docPaper.classList.remove('placing-cursor');
    els.placeBanner.classList.remove('show');
    els.headerSignBtn.classList.remove('placing');
    // 사용자가 직접 취소(취소 버튼/Esc)한 경우 모바일 시트를 다시 올려준다
    if (reopenSheet && isMobileSheet() && state.sheetCollapsed && isDocMode()) setSheetCollapsed(false);
  }
  els.placeHandBtn.addEventListener('click', function () { armPlacement('hand'); });
  els.placeTypeBtn.addEventListener('click', function () { armPlacement('type'); });
  els.placeCancelBtn.addEventListener('click', function () { cancelPlacement(true); });
  els.headerSignBtn.addEventListener('click', function () { armPlacement(state.currentMode); });

  els.docPaper.addEventListener('click', function (e) {
    if (!state.doc) return;
    if (e.target.closest && e.target.closest('.floating-sig')) return;
    if (!isDocMode()) return;
    if (state.placing) {
      placeSigAt(e.clientX, e.clientY);
      return;
    }
    const wasEditing = settleEditing(null);
    if (wasEditing) clearDrafts();
  });

  function placeSigAt(clientX, clientY) {
    if (!isDocMode()) return;
    const paper = els.docPaper;
    const rect = paper.getBoundingClientRect();
    if (!rect.width || !rect.height) return;
    const xPct = clamp(((clientX - rect.left) / rect.width) * 100, 4, 96);
    const yPct = clamp(((clientY - rect.top) / rect.height) * 100, 3, 97);
    const page = currentPageObj();
    if (!page) return;

    if (state.currentMode === 'hand') {
      const made = makeHandSignature();
      if (!made) { cancelPlacement(); showToast('먼저 패드에 손글씨 서명을 그려주세요!'); return; }
      settleEditing(null);
      const sig = {
        id: 'sig_' + (++state.sigSeq), type: 'hand', src: made.src,
        baseH: handBaseHeight(made.aspect), scale: 1, x: xPct, y: yPct, confirmed: false
      };
      page.sigs.push(sig);
      const el = createSigEl(sig);
      els.sigLayer.appendChild(el);
      state.editingId = sig.id;
    } else {
      const text = els.typeInput.value.trim();
      if (!text) { cancelPlacement(); showToast('먼저 서명할 이름을 입력해주세요!'); return; }
      const f = FONTS[state.currentFont] || FONTS.pen;
      settleEditing(null);
      const sig = {
        id: 'sig_' + (++state.sigSeq), type: 'type', text: text,
        fontCss: f.css, fontWeight: f.weight, color: state.currentColor,
        scale: 1, x: xPct, y: yPct, confirmed: false
      };
      page.sigs.push(sig);
      const el = createSigEl(sig);
      els.sigLayer.appendChild(el);
      state.editingId = sig.id;
    }
    updateSigCount();
    cancelPlacement();
    showToast('서명이 놓였어요! 위치·크기 맞춘 뒤 ✓ 누르거나, 또 서명 추가할 수 있어요.', 2800);
  }

  function applySigSize(el, sig) {
    const img = el.querySelector('img');
    if (img) img.style.height = (sig.baseH * sig.scale).toFixed(1) + 'px';
    const txt = el.querySelector('.typed-preview');
    if (txt) txt.style.fontSize = (26 * sig.scale).toFixed(1) + 'px';
    const tip = el.querySelector('.sig-scale-tip');
    if (tip) tip.textContent = Math.round(sig.scale * 100) + '%';
  }

  function createSigEl(sig) {
    const el = document.createElement('div');
    el.className = 'floating-sig' + (sig.confirmed ? '' : ' editing');
    el.dataset.id = sig.id;
    el.style.left = sig.x + '%';
    el.style.top = sig.y + '%';

    const controls = document.createElement('div');
    controls.className = 'sig-controls';
    controls.innerHTML = ''
      + '<button type="button" class="sig-ctrl-btn confirm" data-act="confirm" title="위치 확정">✓</button>'
      + '<button type="button" class="sig-ctrl-btn" data-act="minus" title="작게">−</button>'
      + '<button type="button" class="sig-ctrl-btn" data-act="plus" title="크게">+</button>'
      + '<button type="button" class="sig-ctrl-btn del" data-act="del" title="삭제">✕</button>';
    el.appendChild(controls);

    const tip = document.createElement('div');
    tip.className = 'sig-scale-tip';
    tip.textContent = Math.round(sig.scale * 100) + '%';
    el.appendChild(tip);

    if (sig.type === 'hand') {
      const img = document.createElement('img');
      img.src = sig.src;
      img.alt = '손글씨 서명';
      img.draggable = false;
      img.style.height = (sig.baseH * sig.scale).toFixed(1) + 'px';
      el.appendChild(img);
    } else {
      const span = document.createElement('span');
      span.className = 'typed-preview';
      span.textContent = sig.text;
      span.style.fontFamily = sig.fontCss;
      span.style.fontWeight = String(sig.fontWeight);
      span.style.color = sig.color;
      span.style.fontSize = (26 * sig.scale).toFixed(1) + 'px';
      el.appendChild(span);
    }
    bindSigEvents(el, sig);
    return el;
  }

  function resizeSig(sig, delta) {
    sig.scale = clamp(Math.round((sig.scale + delta) * 10) / 10, 0.3, 2.0);
    const el = findSigEl(sig.id);
    if (el) applySigSize(el, sig);
  }

  function confirmSig(sig) {
    sig.confirmed = true;
    const el = findSigEl(sig.id);
    if (el) el.classList.remove('editing');
    if (state.editingId === sig.id) state.editingId = null;
    clearDrafts();
    updateSigCount();
    showToast('서명 확정 및 패드 초기화! 다시 클릭하면 언제든 옮길 수 있어요.');
  }

  function removeSig(sig) {
    const page = currentPageObj();
    if (page) page.sigs = page.sigs.filter(function (s) { return s.id !== sig.id; });
    const el = findSigEl(sig.id);
    if (el) el.remove();
    if (state.editingId === sig.id) state.editingId = null;
    updateSigCount();
    showToast('서명을 지웠어요.');
  }

  // 편집 중인 서명들을 확정 처리. keepId는 편집 상태를 유지할 서명.
  function settleEditing(keepId) {
    const page = currentPageObj();
    let changed = false;
    if (!page) return false;
    page.sigs.forEach(function (s) {
      if (s.id === keepId) return;
      if (!s.confirmed) { s.confirmed = true; changed = true; }
      const el = findSigEl(s.id);
      if (el) el.classList.remove('editing');
    });
    if (state.editingId && state.editingId !== keepId) state.editingId = null;
    return changed;
  }

  function updateSigCount() {
    const page = currentPageObj();
    const n = page ? page.sigs.length : 0;
    els.sigCountTip.style.display = n > 0 ? 'flex' : 'none';
    els.sigCountNum.textContent = String(n);
    if (els.sheetBarBadge) {
      els.sheetBarBadge.textContent = String(n);
      els.sheetBarBadge.classList.toggle('has-sigs', n > 0);
    }
  }

  els.clearSigsBtn.addEventListener('click', function () {
    const page = currentPageObj();
    if (!page || !page.sigs.length) return;
    showModal({
      icon: '🗑️',
      title: '이 페이지의 서명을 모두 지울까요?',
      msg: '현재 페이지에 놓인 서명 <b>' + page.sigs.length + '개</b>가 삭제됩니다.',
      actions: [
        {
          label: '모두 지우기', cls: 'btn btn-primary', onClick: function () {
            page.sigs = [];
            state.editingId = null;
            els.sigLayer.innerHTML = '';
            updateSigCount();
            hideModal();
            showToast('이 페이지의 서명을 모두 지웠어요.');
          }
        },
        { label: '취소', cls: 'btn', onClick: function () { hideModal(); } }
      ]
    });
  });

  function renderSigLayer() {
    els.sigLayer.innerHTML = '';
    const page = currentPageObj();
    if (!page) { updateSigCount(); return; }
    page.sigs.forEach(function (sig) {
      els.sigLayer.appendChild(createSigEl(sig));
    });
    updateSigCount();
  }

  function bindSigEvents(el, sig) {
    const controls = el.querySelector('.sig-controls');
    controls.addEventListener('pointerdown', function (e) { e.stopPropagation(); });
    controls.addEventListener('click', function (e) {
      e.stopPropagation();
      const btn = e.target.closest ? e.target.closest('[data-act]') : null;
      if (!btn) return;
      const act = btn.dataset.act;
      if (act === 'confirm') confirmSig(sig);
      else if (act === 'minus') resizeSig(sig, -0.1);
      else if (act === 'plus') resizeSig(sig, 0.1);
      else if (act === 'del') removeSig(sig);
    });

    let dragging = false;
    el.addEventListener('pointerdown', function (e) {
      if (e.target.closest && e.target.closest('.sig-controls')) return;
      if (e.pointerType === 'mouse' && e.button !== 0) return;
      if (state.exporting) return;
      e.stopPropagation();
      e.preventDefault();
      settleEditing(sig.id);
      sig.confirmed = false;
      el.classList.add('editing');
      state.editingId = sig.id;
      dragging = true;
      try { el.setPointerCapture(e.pointerId); } catch (err) { /* ignore */ }
    });
    el.addEventListener('pointermove', function (e) {
      if (!dragging) return;
      e.preventDefault();
      const rect = els.docPaper.getBoundingClientRect();
      if (!rect.width || !rect.height) return;
      const xPct = clamp(((e.clientX - rect.left) / rect.width) * 100, 4, 96);
      const yPct = clamp(((e.clientY - rect.top) / rect.height) * 100, 3, 97);
      sig.x = xPct; sig.y = yPct;
      el.style.left = xPct + '%';
      el.style.top = yPct + '%';
    });
    function endDrag() { dragging = false; }
    el.addEventListener('pointerup', endDrag);
    el.addEventListener('pointercancel', endDrag);
    el.addEventListener('lostpointercapture', endDrag);
    el.addEventListener('click', function (e) { e.stopPropagation(); });
  }

  /* ---------- 저장 메뉴 ---------- */
  function openSaveMenu() {
    saveMenuOpen = true;
    els.saveMenu.classList.add('show');
  }
  function closeSaveMenu() {
    saveMenuOpen = false;
    els.saveMenu.classList.remove('show');
  }
  els.saveMenuBtn.addEventListener('click', function (e) {
    e.stopPropagation();
    if (saveMenuOpen) closeSaveMenu(); else openSaveMenu();
  });
  document.addEventListener('click', function (e) {
    if (saveMenuOpen && !e.target.closest('#saveWrap')) closeSaveMenu();
  });
  els.menuSavePdf.addEventListener('click', function () { closeSaveMenu(); savePDF(); });
  els.menuSavePng.addEventListener('click', function () { closeSaveMenu(); savePNG(); });
  els.savePdfBtn.addEventListener('click', function () { savePDF(); });
  els.savePngBtn.addEventListener('click', function () { savePNG(); });

  /* ---------- 저장(내보내기) ---------- */
  function dataURLToBlob(dataURL) {
    const parts = String(dataURL).split(',');
    const mime = (parts[0].match(/:(.*?);/) || [])[1] || 'application/octet-stream';
    const bin = atob(parts[1]);
    const len = bin.length;
    const arr = new Uint8Array(len);
    for (let i = 0; i < len; i++) arr[i] = bin.charCodeAt(i);
    return new Blob([arr], { type: mime });
  }

  async function capturePaper() {
    const paper = els.docPaper;
    paper.classList.add('exporting');
    document.body.classList.add('exporting');
    try { window.scrollTo(0, 0); } catch (e) { /* ignore */ }
    await nextFrame();
    await nextFrame();
    try { if (document.fonts && document.fonts.ready) await document.fonts.ready; } catch (e) { /* ignore */ }
    const w = paper.offsetWidth, h = paper.offsetHeight;
    let scale = 2;
    const maxDim = 14000;
    if (Math.max(w, h) * scale > maxDim) scale = Math.max(1, maxDim / Math.max(w, h));
    let canvas;
    try {
      canvas = await window.html2canvas(paper, {
        scale: scale,
        backgroundColor: '#ffffff',
        useCORS: true,
        logging: false,
        scrollX: 0,
        scrollY: 0,
        windowWidth: Math.max(document.documentElement.clientWidth || 0, w + 20),
        windowHeight: Math.max(document.documentElement.clientHeight || 0, h + 20)
      });
    } finally {
      paper.classList.remove('exporting');
      document.body.classList.remove('exporting');
      await nextFrame();
      if (state.mode === 'pptx') fitSlide();
      applyZoom();
    }
    return { canvas: canvas, cssW: w, cssH: h };
  }

  function finishExport(blob, fileName, kind) {
    const url = URL.createObjectURL(blob);
    modalBlobUrl = url;
    // 일반 브라우저에서는 자동으로 다운로드 시작
    try {
      const a = document.createElement('a');
      a.href = url;
      a.download = fileName;
      a.style.display = 'none';
      document.body.appendChild(a);
      a.click();
      setTimeout(function () { if (a.parentNode) a.parentNode.removeChild(a); }, 1500);
    } catch (e) { /* 자동 다운로드가 막힌 환경은 모달 버튼으로 저장 */ }

    showModal({
      icon: '✅',
      title: kind + ' 저장 준비 완료',
      msg: '브라우저 다운로드가 자동으로 시작되지 않으면 아래 <b>파일 저장</b> 버튼을 눌러 저장하세요.<br>파일은 서버에 저장되지 않고 이 기기 안에서만 만들어졌어요.',
      extraHtml: '<div class="modal-file">' + escapeHtml(fileName) + '</div>',
      actions: [
        { label: '💾 파일 저장', cls: 'btn btn-primary', href: url, download: fileName },
        { label: '닫기', cls: 'btn', onClick: function () { hideModal(); } }
      ]
    });
    showToast(kind + ' 저장 완료: ' + fileName, 3000);
  }

  async function savePDF() {
    if (!state.doc || !isDocMode()) { showToast('저장할 문서가 없습니다.'); return; }
    if (state.exporting) return;
    closeSaveMenu();
    if (typeof window.html2canvas === 'undefined' || !window.jspdf || !window.jspdf.jsPDF) {
      showToast('저장 라이브러리를 불러오지 못했어요.'); return;
    }
    const doc = state.doc;
    const prevPage = state.page;
    const { jsPDF } = window.jspdf;
    state.exporting = true;
    let pdf = null;
    try {
      await nextFrame();
      for (let i = 0; i < doc.pages.length; i++) {
        if (state.doc !== doc) throw new Error('문서가 변경되었습니다.');
        showToast('PDF로 저장하는 중… (' + (i + 1) + '/' + doc.pages.length + ')', 8000);
        if (state.page !== i) await renderPage(i);
        const res = await capturePaper();
        const cssW = res.cssW, cssH = res.cssH;
        const wPt = cssW * 0.75, hPt = cssH * 0.75;
        const orientation = cssW >= cssH ? 'landscape' : 'portrait';
        const format = [wPt, hPt];
        if (!pdf) pdf = new jsPDF({ orientation: orientation, unit: 'pt', format: format, compress: true });
        else pdf.addPage(format, orientation);
        const imgData = res.canvas.toDataURL('image/png');
        pdf.addImage(imgData, 'PNG', 0, 0, wPt, hPt, undefined, 'FAST');
        res.canvas.width = 0; res.canvas.height = 0;
      }
      if (state.doc !== doc) throw new Error('문서가 변경되었습니다.');
      const fileName = baseName(doc.fileName) + '.pdf';
      const blob = pdf.output('blob');
      if (state.page !== prevPage) await renderPage(prevPage);
      state.exporting = false;
      finishExport(blob, fileName, 'PDF');
    } catch (err) {
      console.error('[잉뷰어] PDF 저장 실패', err);
      state.exporting = false;
      showToast('PDF 저장에 실패했어요: ' + ((err && err.message) || '알 수 없는 오류'), 3600);
      if (state.doc === doc && state.page !== prevPage) { try { await renderPage(prevPage); } catch (e) { /* ignore */ } }
      else applyZoom();
    }
  }

  async function savePNG() {
    if (!state.doc || !isDocMode()) { showToast('저장할 문서가 없습니다.'); return; }
    if (state.exporting) return;
    closeSaveMenu();
    if (typeof window.html2canvas === 'undefined') { showToast('저장 라이브러리를 불러오지 못했어요.'); return; }
    const doc = state.doc;
    state.exporting = true;
    try {
      await nextFrame();
      showToast('이미지로 저장하는 중…', 8000);
      if (doc.type === 'pdf' && !(doc.pages[state.page]._canvasEl)) await renderPdfInto(state.page);
      const res = await capturePaper();
      const blob = dataURLToBlob(res.canvas.toDataURL('image/png'));
      res.canvas.width = 0; res.canvas.height = 0;
      const multi = doc.pages.length > 1;
      const fileName = baseName(doc.fileName) + (multi ? '_' + (state.page + 1) + '페이지' : '') + '.png';
      state.exporting = false;
      finishExport(blob, fileName, 'PNG');
    } catch (err) {
      console.error('[잉뷰어] 이미지 저장 실패', err);
      state.exporting = false;
      showToast('이미지 저장에 실패했어요: ' + ((err && err.message) || '알 수 없는 오류'), 3600);
      applyZoom();
    }
  }

  /* ---------- 키보드 ---------- */
  document.addEventListener('keydown', function (e) {
    const tag = (e.target && e.target.tagName || '').toLowerCase();
    const typing = tag === 'input' || tag === 'textarea';
    if (e.key === 'Escape') {
      if (!els.customConfirmModal.hidden) { resolveConfirm(false); return; }
      if (!els.modalBackdrop.hidden) {
        if (state.pdfPending) { hideModal(); restoreActiveView(); } // 암호 모달은 취소 가능
        else hideModal();
        return;
      }
      if (state.placing) { cancelPlacement(true); return; }
      const wasEditing = settleEditing(null);
      if (wasEditing) clearDrafts();
      if (saveMenuOpen) { closeSaveMenu(); return; }
      if (wasEditing) return;
      if (typing) return;
      if (state.doc) { closeActiveTab(); return; }
      return;
    }
    if (typing) return;
    if (!els.modalBackdrop.hidden) return;
    if (e.key === 'ArrowLeft') { if (!e.ctrlKey && !e.metaKey) changePage(-1); }
    else if (e.key === 'ArrowRight') { if (!e.ctrlKey && !e.metaKey) changePage(1); }
  });

  // 패드 크기 변화 감지 (패널 표시/회전 등)
  if (typeof ResizeObserver !== 'undefined') {
    const ro = new ResizeObserver(function () {
      if (els.panelRight.classList.contains('hidden')) return;
      const r = els.padWrap.getBoundingClientRect();
      if (!r.width || !r.height) return;
      if (Math.round(r.width * Math.min(3, window.devicePixelRatio || 1)) !== padCanvas.width ||
          Math.round(r.height * Math.min(3, window.devicePixelRatio || 1)) !== padCanvas.height) {
        resizePad();
      }
    });
    ro.observe(els.padWrap);
  }

  // 폰트 로드 완료 후 레이아웃 재조정
  if (document.fonts && document.fonts.ready) {
    document.fonts.ready.then(function () {
      if (state.doc) { if (state.mode === 'pptx') fitSlide(); applyZoom(); }
    }).catch(function () { /* ignore */ });
  }

  /* ---------- 인앱 브라우저(카카오톡 등) 감지 → 기본 브라우저(인터넷창) 열기 ---------- */
  const INAPP_TEXT = '기본 브라우저(인터넷창)으로 열어야 정상작동합니다.';
  const inApp = {
    detected: false, kind: null, href: '', autoTriggered: false, autoTriggeredAt: 0,
    openCount: 0, dismissed: false, noticeText: INAPP_TEXT
  };

  function detectInAppKind(ua) {
    const s = String(ua || '');
    const low = s.toLowerCase();
    // 데스크톱 앱(잉뷰어 Tauri/Electron)은 인앱 브라우저가 아니다 → 카카오톡 안내·리다이렉트 절대 실행 안 함
    if (isTauriShell() || (window.ingDesktop && window.ingDesktop.isDesktop)) return null;
    // 피클 미니앱 웹뷰(피클 앱)는 절대 대상이 아니다
    if (low.indexOf('pickle') !== -1) return null;
    if (low.indexOf('kakaotalk') !== -1) return 'kakaotalk';
    if (low.indexOf('instagram') !== -1) return 'instagram';
    if (low.indexOf('fban') !== -1 || low.indexOf('fbav') !== -1 || low.indexOf('fb_iab') !== -1) return 'facebook';
    if (/(^|[^a-z])line([/\s;)]|$)/i.test(s)) return 'line';
    if (low.indexOf('naver') !== -1) return 'naver';
    if (low.indexOf('daumapps') !== -1 || low.indexOf('kakaostory') !== -1) return 'daum';
    if (low.indexOf('tiktok') !== -1 || low.indexOf('musical_ly') !== -1) return 'tiktok';
    return null;
  }

  function buildExternalHref(kind) {
    const current = document.URL || '';
    if (kind === 'kakaotalk') {
      // 카카오톡 인앱 → 외부 기본 브라우저로 즉시 열기 (스크립트 이동 없이 <a href> 사용)
      return 'kakaotalk://web/openExternal?url=' + encodeURIComponent(current);
    }
    if (/android/i.test(navigator.userAgent || '')) {
      try {
        const u = new URL(current);
        const scheme = u.protocol.replace(':', '');
        if (scheme === 'http' || scheme === 'https') {
          const rest = u.host + u.pathname + u.search + u.hash;
          return 'intent://' + rest + '#Intent;scheme=' + scheme +
            ';package=com.android.chrome;S.browser_fallback_url=' + encodeURIComponent(current) + ';end';
        }
      } catch (e) { /* file:// 등은 아래 기본 링크 사용 */ }
    }
    return current;
  }

  function setupInAppGuide() {
    const banner = $('inAppBanner');
    const miniBar = $('inAppMiniBar');
    const openBtn = $('inAppOpenBtn');
    const miniOpenBtn = $('inAppMiniOpenBtn');
    const closeBtn = $('inAppCloseBtn');
    if (!banner || !openBtn) return;
    const kind = detectInAppKind(navigator.userAgent);
    inApp.kind = kind;
    inApp.detected = !!kind;
    if (!kind) {
      banner.hidden = true;
      if (miniBar) miniBar.hidden = true;
      return;
    }
    const href = buildExternalHref(kind);
    inApp.href = href;
    document.body.classList.add('inapp-browser');
    document.body.dataset.inapp = kind;

    function configLink(a) {
      if (!a) return;
      a.setAttribute('href', href);
      if (kind === 'kakaotalk') {
        a.removeAttribute('target');
      } else {
        a.setAttribute('target', '_blank');
        a.setAttribute('rel', 'noopener');
      }
    }
    configLink(openBtn);
    configLink(miniOpenBtn);

    function emit(auto) {
      try {
        document.dispatchEvent(new CustomEvent('ingviewer:external-open', {
          detail: { kind: kind, href: href, auto: !!auto }
        }));
      } catch (e) { /* ignore */ }
    }

    function showBanner(flash) {
      banner.hidden = false;
      if (miniBar) miniBar.hidden = true;
      inApp.dismissed = false;
      if (flash) {
        banner.classList.remove('inapp-flash');
        void banner.offsetWidth;
        banner.classList.add('inapp-flash');
      }
    }

    if (closeBtn) closeBtn.addEventListener('click', function () {
      banner.hidden = true;
      inApp.dismissed = true;
      if (miniBar) miniBar.hidden = false;
    });

    [openBtn, miniOpenBtn].forEach(function (a) {
      if (!a) return;
      a.addEventListener('click', function () {
        inApp.openCount++;
        emit(!!inApp._autoClicking);
      });
    });

    // 페이지 로드 시 카카오톡 인앱은 자동으로 외부 기본 브라우저(새 창/인터넷창) 열기
    if (kind === 'kakaotalk') {
      setTimeout(function () {
        if (inApp.autoTriggered) return;
        inApp.autoTriggered = true;
        inApp.autoTriggeredAt = Date.now();
        inApp._autoClicking = true;
        try { openBtn.click(); } catch (e) { /* ignore */ }
        inApp._autoClicking = false;
      }, 250);
    }

    showBanner(false);
    inApp.showBanner = function () { showBanner(true); };
  }

  /* ---------- 데스크톱 앱(잉뷰어 Tauri v2) 브릿지 ---------- */
  // window.__TAURI__ 는 데스크톱 앱(withGlobalTauri)에서만 존재한다. (웹 버전에는 없음)
  function isTauriShell() {
    return !!(window.__TAURI__ || (typeof window.__TAURI_INTERNALS__ !== 'undefined' && window.__TAURI_INTERNALS__));
  }

  function tauriInvoke(cmd, args) {
    const T = window.__TAURI__ || {};
    if (T.core && typeof T.core.invoke === 'function') return T.core.invoke(cmd, args);
    if (typeof T.invoke === 'function') return T.invoke(cmd, args);
    return Promise.reject(new Error('Tauri invoke API를 찾을 수 없습니다.'));
  }

  function tauriListen(eventName, handler) {
    const T = window.__TAURI__ || {};
    if (T.event && typeof T.event.listen === 'function') return T.event.listen(eventName, handler);
    return Promise.reject(new Error('Tauri event API를 찾을 수 없습니다.'));
  }

  function base64ToBytes(b64) {
    const bin = atob(String(b64 || ''));
    const len = bin.length;
    const bytes = new Uint8Array(len);
    for (let i = 0; i < len; i++) bytes[i] = bin.charCodeAt(i);
    return bytes;
  }

  function tauriPayloadToFile(payload) {
    if (!payload || !payload.name || typeof payload.data_base64 !== 'string') return null;
    const bytes = base64ToBytes(payload.data_base64);
    return new File([bytes], payload.name, { lastModified: Date.now() });
  }

  // 여러 파일이 한꺼번에 넘어와도 순서대로 하나씩 새 탭으로 열리도록 직렬 큐로 처리
  let tauriOpenChain = Promise.resolve();
  function openTauriPayloads(list) {
    const items = Array.isArray(list) ? list : (list ? [list] : []);
    items.forEach(function (payload) {
      tauriOpenChain = tauriOpenChain.then(function () {
        try {
          const file = tauriPayloadToFile(payload);
          if (!file) return null;
          return Promise.resolve(openFile(file)).catch(function (err) {
            console.warn('[잉뷰어] 앱 파일 열기 실패:', (err && err.message) || err);
          });
        } catch (err) {
          console.warn('[잉뷰어] 앱 파일 열기 실패:', (err && err.message) || err);
          return null;
        }
      });
    });
  }

  function initTauriBridge() {
    if (!isTauriShell()) return;
    // 앱이 주입하는 원격 브릿지(initialization_script)와 중복 등록 방지
    if (window.__ING_TAURI_REMOTE_BRIDGE__) return;
    window.__ING_TAURI_REMOTE_BRIDGE__ = true;

    // 1) 이미 열린 창에 다른 파일을 더블클릭 → Rust 가 emit('ing-open-file', payload)
    // 2) 앱 시작 시 더블클릭으로 넘어온 초기 파일 → invoke('take_pending_files')
    //    (리스너를 먼저 등록한 뒤 대기분을 가져가므로 그 사이에 들어온 파일도 놓치지 않음)
    const startPending = function () {
      tauriInvoke('take_pending_files').then(function (list) {
        if (list && list.length) openTauriPayloads(list);
      }).catch(function (err) {
        console.warn('[잉뷰어] 대기 파일 확인 실패:', (err && err.message) || err);
      });
    };

    tauriListen('ing-open-file', function (event) {
      const payload = event && event.payload !== undefined ? event.payload : event;
      if (payload) openTauriPayloads(payload);
    }).then(startPending).catch(startPending);

    // 외부 링크(https://cydori.kr 등)는 앱 안이 아니라 기본 브라우저로 열기
    document.addEventListener('click', function (e) {
      const target = e.target;
      const a = target && target.closest ? target.closest('a[href]') : null;
      if (!a) return;
      const href = a.getAttribute('href') || '';
      if (/^https?:\/\//i.test(href)) {
        e.preventDefault();
        tauriInvoke('open_external', { url: href }).catch(function (err) {
          console.warn('[잉뷰어] 외부 링크 열기 실패:', (err && err.message) || err);
        });
      }
    }, true);
  }

  /* ---------- 초기화 ---------- */
  function init() {
    setupInAppGuide();
    renderTabsBar();
    applyModeUI();
    updateNav();
    els.zoomLabel.textContent = '100%';
    resizePad();
    setSheetCollapsed(isMobileSheet());
  }
  init();
  initTauriBridge();

  // 테스트/디버깅용 노출
  window.INGApp = {
    state: state,
    tabs: tabs,
    getActiveTabId: function () { return activeTabId; },
    openFile: openFile,
    handleFiles: handleFiles,
    closeTab: closeTab,
    closeActiveTab: closeActiveTab,
    activateTab: activateTab,
    savePDF: savePDF,
    savePNG: savePNG,
    capturePaper: capturePaper,
    armPlacement: armPlacement,
    placeSigAt: placeSigAt,
    setSheetCollapsed: setSheetCollapsed,
    toggleSheet: toggleSheet,
    isMobileSheet: isMobileSheet,
    goToPage: goToPage,
    setZoom: setZoom,
    clearPad: clearPad,
    pad: pad,
    els: els,
    inApp: inApp,
    detectInAppKind: detectInAppKind
  };
})();
