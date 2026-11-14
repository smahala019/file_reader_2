/**
 * DocFlow — Word Multi-Page Document Editor (from wordpage.html)
 * Integrated exclusively for .docx / .doc file editing
 */

(function (window) {
  'use strict';

  /* ================================================================
     CONFIGURATION
     ================================================================ */
  const CONFIG = {
    pageW: 210, pageH: 297,
    marginTop: 25, marginBottom: 25,
    marginLeft: 25, marginRight: 25,
    headerH: 15, footerH: 15,
    gap: 10,
    defaultFont: 'Calibri',
    defaultFontSize: 11,
    defaultLineHeight: '1.15',
    defaultParaSpacing: '8pt',
    showHeader: false,
    showFooter: false,
  };

  /* ================================================================
     STATE
     ================================================================ */
  let pageEls = [];
  let docFlowEl = null;
  let docBodyEl = null;
  let isRepaginating = false;
  let repaginationScheduled = false;
  let savedSel = null;          // index-based snapshot (for undo/fallback)
  let caretRef = null;          // { el, offset } — exact caret block tracking
  let selStartRef = null;       // { el, offset } — selection start
  let selEndRef = null;         // { el, offset } — selection end
  let scrollAnchor = null;
  let activePageIndex = 0;
  let isInitialized = false;

  const undoStack = [];
  const redoStack = [];
  const MAX_UNDO = 100;

  /* ================================================================
     CSS VARIABLE MANAGEMENT
     ================================================================ */
  function applyConfigToCSS() {
    const r = document.documentElement.style;
    r.setProperty('--page-w', CONFIG.pageW + 'mm');
    r.setProperty('--page-h', CONFIG.pageH + 'mm');
    r.setProperty('--page-padding', CONFIG.marginLeft + 'mm');
    r.setProperty('--header-h', CONFIG.headerH + 'mm');
    r.setProperty('--footer-h', CONFIG.footerH + 'mm');
    r.setProperty('--gap', CONFIG.gap + 'mm');
  }

  /* ================================================================
     INITIALIZATION
     ================================================================ */
  function init() {
    if (isInitialized) return;
    isInitialized = true;

    applyConfigToCSS();
    try {
      document.execCommand('styleWithCSS', false, true);
      document.execCommand('defaultParagraphSeparator', false, 'p');
    } catch (_) {}

    buildPageStructure();
    setupHeaderFooter();
    applyHeaderFooterVisibility();
    bindDocEvents();
    bindStatusButtons();
    bindKeyboard();
    pushUndo();
    updateStatus();

    if (docFlowEl) {
      docFlowEl.style.fontFamily = CONFIG.defaultFont;
      docFlowEl.style.fontSize = CONFIG.defaultFontSize + 'pt';
      docFlowEl.style.lineHeight = CONFIG.defaultLineHeight;
    }
  }

  /* ================================================================
     PAGE STRUCTURE
     - ONE global list of blocks distributed across pages by height.
     - EVERY page is contenteditable="true".
     - When the previous page is full, the next page is created and
       typing continues there seamlessly.
     - Pages are never removed automatically — only via Backspace/Delete
       on an empty page (MS Word style).
     ================================================================ */
  function buildPageStructure(initialHtml) {
    const ws = document.getElementById('workspaceInner');
    if (!ws) return;
    ws.innerHTML = '';
    pageEls = [];

    const p0 = createPageElement(0);
    ws.appendChild(p0);
    pageEls.push(p0);

    docBodyEl = p0.querySelector('.page-body');
    docFlowEl = p0.querySelector('.doc-flow');
    docFlowEl.dataset.empty = 'true';

    if (initialHtml && initialHtml.trim() && initialHtml.trim() !== '<p><br></p>') {
      docFlowEl.innerHTML = initialHtml;
      docFlowEl.dataset.empty = 'false';
    } else {
      const p = document.createElement('p');
      p.innerHTML = '<br>';
      docFlowEl.appendChild(p);
    }

    paginate();
  }

  function createPageElement(idx) {
    const page = document.createElement('div');
    page.className = 'page';
    page.dataset.pageIndex = idx;

    const header = document.createElement('div');
    header.className = 'page-header hf-hidden';
    const hfH = document.createElement('div');
    hfH.className = 'hf-area empty-hf';
    hfH.contentEditable = 'false';
    hfH.dataset.placeholder = idx === 0 ? 'Header — click to edit' : '';
    hfH.dataset.pageIndex = idx;
    hfH.dataset.region = 'header';
    header.appendChild(hfH);

    const body = document.createElement('div');
    body.className = 'page-body';
    const flow = document.createElement('div');
    flow.className = 'doc-flow';
    flow.contentEditable = 'true';
    flow.spellcheck = false;
    body.appendChild(flow);

    const footer = document.createElement('div');
    footer.className = 'page-footer hf-hidden';
    const hfF = document.createElement('div');
    hfF.className = 'hf-area empty-hf';
    hfF.contentEditable = 'false';
    hfF.dataset.placeholder = idx === 0 ? 'Footer — click to edit' : '';
    hfF.dataset.pageIndex = idx;
    hfF.dataset.region = 'footer';
    footer.appendChild(hfF);

    page.appendChild(header);
    page.appendChild(body);
    page.appendChild(footer);

    const pageNum = document.createElement('div');
    pageNum.className = 'page-num-display';
    pageNum.style.cssText = 'position:absolute;right:0;bottom:0;font-size:9pt;color:#888;';
    footer.appendChild(pageNum);

    return page;
  }

  /* ================================================================
     HEADER / FOOTER — applied on demand
     ================================================================ */
  let headerSource = null;
  let footerSource = null;

  function setupHeaderFooter() {
    if (!pageEls.length) return;
    headerSource = pageEls[0].querySelector('.page-header .hf-area');
    footerSource = pageEls[0].querySelector('.page-footer .hf-area');

    [headerSource, footerSource].forEach(el => {
      if (!el) return;
      el.addEventListener('input', () => { syncHeaderFooter(); });
      el.addEventListener('focus', () => { el.classList.remove('empty-hf'); });
      el.addEventListener('blur', () => {
        if (el.textContent.trim() === '') el.classList.add('empty-hf');
      });
      el.addEventListener('keydown', handleHFKeydown);
    });
  }

  function applyHeaderFooterVisibility() {
    pageEls.forEach(pg => {
      const h = pg.querySelector('.page-header');
      const f = pg.querySelector('.page-footer');
      if (h) h.classList.toggle('hf-hidden', !CONFIG.showHeader);
      if (f) f.classList.toggle('hf-hidden', !CONFIG.showFooter);
    });
    if (headerSource) headerSource.contentEditable = CONFIG.showHeader ? 'true' : 'false';
    if (footerSource) footerSource.contentEditable = CONFIG.showFooter ? 'true' : 'false';
    syncHeaderFooter();
    updateHFToggleButtons();
  }

  function setShowHeader(v) {
    CONFIG.showHeader = !!v;
    applyHeaderFooterVisibility();
    if (window.DocFlow && window.DocFlow.setModified) window.DocFlow.setModified(true);
    if (window.DocFlow && window.DocFlow.triggerAutoSaveTimer) window.DocFlow.triggerAutoSaveTimer();
  }

  function setShowFooter(v) {
    CONFIG.showFooter = !!v;
    applyHeaderFooterVisibility();
    if (window.DocFlow && window.DocFlow.setModified) window.DocFlow.setModified(true);
    if (window.DocFlow && window.DocFlow.triggerAutoSaveTimer) window.DocFlow.triggerAutoSaveTimer();
  }

  function updateHFToggleButtons() {
    const bh = document.getElementById('btnToggleHeader');
    const bf = document.getElementById('btnToggleFooter');
    if (bh) bh.classList.toggle('active', !!CONFIG.showHeader);
    if (bf) bf.classList.toggle('active', !!CONFIG.showFooter);
  }

  function bindStatusButtons() {
    const bh = document.getElementById('btnToggleHeader');
    const bf = document.getElementById('btnToggleFooter');
    if (bh) bh.onclick = () => setShowHeader(!CONFIG.showHeader);
    if (bf) bf.onclick = () => setShowFooter(!CONFIG.showFooter);
  }

  function handleHFKeydown(e) {
    if (e.key === 'p' && e.ctrlKey && e.shiftKey) {
      e.preventDefault();
      document.execCommand('insertText', false, '{PAGE}');
      syncHeaderFooter();
    }
  }

  function syncHeaderFooter() {
    if (!headerSource || !footerSource) return;
    const hHTML = headerSource.innerHTML;
    const fHTML = footerSource.innerHTML;
    pageEls.forEach((pg, i) => {
      if (i === 0) return;
      const h = pg.querySelector('.page-header .hf-area');
      const f = pg.querySelector('.page-footer .hf-area');
      if (h) {
        h.innerHTML = processHFHTML(hHTML, i);
        if (h.textContent.trim() !== '') h.classList.remove('empty-hf'); else h.classList.add('empty-hf');
      }
      if (f) {
        f.innerHTML = processHFHTML(fHTML, i);
        if (f.textContent.trim() !== '') f.classList.remove('empty-hf'); else f.classList.add('empty-hf');
      }
    });
  }

  function processHFHTML(html, pageIndex) {
    return html
      .replace(/\{PAGE\}/g, String(pageIndex + 1))
      .replace(/\{NUMPAGES\}/g, String(pageEls.length));
  }

  /* ================================================================
     CARET / SELECTION (page-agnostic)
     The caret is tracked by BLOCK ELEMENT reference + char offset so it
     survives moving between pages AND splitting across page boundaries.
     ================================================================ */
  function getAncestorFlow(node) {
    let n = node;
    while (n && n !== document.body) {
      if (n.nodeType === 1 && n.classList && n.classList.contains('doc-flow')) return n;
      n = n.parentNode;
    }
    return null;
  }

  function getAncestorBlock(node, flow) {
    let n = node;
    while (n && n !== document.body) {
      if (n.parentNode === flow) return n;
      n = n.parentNode;
    }
    return null;
  }

  function globalBlockIndex(flow, block) {
    let idx = 0;
    for (let i = 0; i < pageEls.length; i++) {
      const f = pageEls[i].querySelector('.doc-flow');
      if (f === flow) {
        const local = Array.prototype.indexOf.call(f.children, block);
        return local < 0 ? -1 : idx + local;
      }
      idx += f.children.length;
    }
    return -1;
  }

  function posInfo(container, offset) {
    const flow = getAncestorFlow(container);
    if (!flow) return null;
    const block = getAncestorBlock(container, flow);
    if (!block || block.nodeType !== 1) return null;
    const gIdx = globalBlockIndex(flow, block);
    if (gIdx < 0) return null;
    const r = document.createRange();
    r.selectNodeContents(block);
    try { r.setEnd(container, offset); } catch (e) { return { blockIdx: gIdx, offset: 0, el: block }; }
    return { blockIdx: gIdx, offset: r.toString().length, el: block };
  }

  function saveCaretContext() {
    const sel = window.getSelection();
    if (!sel.rangeCount) return;
    const range = sel.getRangeAt(0);
    if (!sel.isCollapsed) {
      const s = posInfo(range.startContainer, range.startOffset);
      const e = posInfo(range.endContainer, range.endOffset);
      if (s && e) {
        savedSel = { collapsed: false, start: s, end: e };
        selStartRef = { el: s.el, offset: s.offset };
        selEndRef = { el: e.el, offset: e.offset };
      }
      return;
    }
    const info = posInfo(range.startContainer, range.startOffset);
    if (info) {
      savedSel = { collapsed: true, blockIdx: info.blockIdx, offset: info.offset };
      caretRef = { el: info.el, offset: info.offset };
    }
  }

  function textPosInBlock(block, charOffset) {
    const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT, null);
    let remaining = charOffset, last = null, node;
    while ((node = walker.nextNode())) {
      last = node;
      if (remaining <= node.textContent.length) return { node: node, offset: remaining };
      remaining -= node.textContent.length;
    }
    if (last) return { node: last, offset: last.textContent.length };
    return null;
  }

  function setCaretOffsetInBlock(block, offset) {
    const pos = textPosInBlock(block, offset);
    try {
      const range = document.createRange();
      if (pos) {
        range.setStart(pos.node, pos.offset);
      } else {
        range.selectNodeContents(block);
        range.collapse(true);
      }
      range.collapse(true);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
    } catch (e) {}
    scrollCaretIntoView();
  }

  function setSelectionInBlocks(startBlock, startOff, endBlock, endOff) {
    try {
      const s = textPosInBlock(startBlock, startOff) || { node: startBlock, offset: 0 };
      const e = textPosInBlock(endBlock, endOff) || { node: endBlock, offset: endBlock.childNodes.length };
      const r = document.createRange();
      r.setStart(s.node, Math.min(s.offset, s.node.length || 0));
      r.setEnd(e.node, Math.min(e.offset, e.node.length || 0));
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(r);
    } catch (err) {}
    scrollCaretIntoView();
  }

  function restoreCaretContext(blocks) {
    if (!savedSel) return;
    if (savedSel.collapsed && savedSel.blockIdx != null) {
      const b = blocks[Math.min(savedSel.blockIdx, blocks.length - 1)];
      if (b) setCaretOffsetInBlock(b, savedSel.offset);
    } else if (savedSel.start && savedSel.end) {
      const sb = blocks[Math.min(savedSel.start.blockIdx, blocks.length - 1)];
      const eb = blocks[Math.min(savedSel.end.blockIdx, blocks.length - 1)];
      if (sb && eb) setSelectionInBlocks(sb, savedSel.start.offset, eb, savedSel.end.offset);
    }
  }

  function isInFlow(el) {
    return !!(el && el.parentElement && el.parentElement.classList &&
              el.parentElement.classList.contains('doc-flow'));
  }

  function pageIndexOfEl(el) {
    const flow = getAncestorFlow(el);
    if (!flow) return 0;
    for (let i = 0; i < pageEls.length; i++) {
      if (pageEls[i].querySelector('.doc-flow') === flow) return i;
    }
    return 0;
  }

  /* When the caret's block is SPLIT at a page boundary, move the caret
     reference into the piece that actually contains the caret position */
  function remapCaretRef(ref, origBlock, splitResult) {
    if (!ref || ref.el !== origBlock) return;
    const fitPart = splitResult.fitPart;
    const remPart = splitResult.remainingPart;
    if (fitPart && remPart) {
      const fitLen = fitPart.textContent.length;
      if (ref.offset <= fitLen) {
        ref.el = fitPart;
        ref.offset = Math.min(ref.offset, fitLen);
      } else {
        ref.el = remPart;
        const splitAt = (splitResult.splitAt != null) ? splitResult.splitAt : fitLen;
        const off = ref.offset - splitAt;
        ref.offset = Math.max(0, Math.min(off, remPart.textContent.length));
      }
    } else if (fitPart && !remPart) {
      ref.el = fitPart;
      ref.offset = Math.min(ref.offset, fitPart.textContent.length);
    } else if (!fitPart && remPart) {
      ref.el = remPart;
    }
  }

  function scrollCaretIntoView() {
    const sel = window.getSelection();
    if (!sel.rangeCount) return;
    const range = sel.getRangeAt(0);
    const rect = range.getBoundingClientRect();
    const ws = document.getElementById('workspace');
    if (!ws) return;
    const wsRect = ws.getBoundingClientRect();
    if (rect.top < wsRect.top + 60) {
      ws.scrollBy(0, rect.top - wsRect.top - 80);
    } else if (rect.bottom > wsRect.bottom - 20) {
      ws.scrollBy(0, rect.bottom - wsRect.bottom + 30);
    }
  }

  function updateActivePageFromCaret() {
    let target = pageEls.length - 1;
    if (savedSel && savedSel.blockIdx != null) {
      let running = 0;
      for (let i = 0; i < pageEls.length; i++) {
        const count = pageEls[i].querySelector('.doc-flow').children.length;
        if (savedSel.blockIdx < running + count) { target = i; break; }
        running += count;
      }
    }
    activePageIndex = Math.max(0, target);
    if (pageEls[activePageIndex]) {
      docFlowEl = pageEls[activePageIndex].querySelector('.doc-flow');
      docBodyEl = pageEls[activePageIndex].querySelector('.page-body');
    }
  }

  /* ================================================================
     PAGINATION ENGINE
     Rule: if the previous page is full, the next page is created and
     content (plus the caret) continues there.
     ================================================================ */
  function getBodyHeightPx(pageEl) {
    const body = pageEl.querySelector('.page-body');
    return body ? body.clientHeight : 900;
  }

  function collectAllBlocks() {
    const blocks = [];
    pageEls.forEach(pg => {
      const flow = pg.querySelector('.doc-flow');
      if (!flow) return;
      Array.from(flow.children).forEach(b => {
        if (b.tagName === 'BR') return;
        blocks.push(b);
      });
    });
    return blocks;
  }

  function paginate() {
    if (isRepaginating) {
      repaginationScheduled = true;
      return;
    }
    if (!pageEls.length) return;
    isRepaginating = true;

    try {
      // Fresh caret snapshot
      savedSel = null; caretRef = null; selStartRef = null; selEndRef = null;
      saveCaretContext();
      saveScrollAnchor();

      // Working copies — these are remapped when blocks get split
      const wCaret = caretRef ? { el: caretRef.el, offset: caretRef.offset } : null;
      const wStart = selStartRef ? { el: selStartRef.el, offset: selStartRef.offset } : null;
      const wEnd = selEndRef ? { el: selEndRef.el, offset: selEndRef.offset } : null;

      // Safety: wrap any stray text directly inside a flow into a <p>
      pageEls.forEach(pg => {
        const flow = pg.querySelector('.doc-flow');
        if (!flow) return;
        Array.from(flow.childNodes).forEach(n => {
          if (n.nodeType === 3) {
            if (n.textContent.trim() !== '') {
              const p = document.createElement('p');
              flow.insertBefore(p, n);
              p.appendChild(n);
            } else {
              n.remove();
            }
          }
        });
      });

      // Collect ALL blocks from ALL pages, then detach them
      const allBlocks = collectAllBlocks();
      allBlocks.forEach(b => { if (b.parentNode) b.parentNode.removeChild(b); });

      const bodyHPx = getBodyHeightPx(pageEls[0]);

      let blockIdx = 0;
      let currentPageIdx = 0;
      let usedH = 0;
      let currentPageFlow = pageEls[0].querySelector('.doc-flow');

      while (blockIdx < allBlocks.length) {
        const block = allBlocks[blockIdx];
        const blockH = measureBlockHeight(block, pageEls[0]);

        if (blockH > bodyHPx && blockH > 20) {
          // Block is taller than a whole page — split it at line boundaries
          if (usedH > 4) {
            currentPageIdx++;
            ensurePage(currentPageIdx);
            currentPageFlow = pageEls[currentPageIdx].querySelector('.doc-flow');
            usedH = 0;
          }
          const splitResult = splitBlock(block, bodyHPx - usedH, pageEls[currentPageIdx], bodyHPx);

          // Keep the caret refs pointing at the right piece
          remapCaretRef(wCaret, block, splitResult);
          remapCaretRef(wStart, block, splitResult);
          remapCaretRef(wEnd, block, splitResult);

          if (splitResult.fitPart) {
            currentPageFlow.appendChild(splitResult.fitPart);
            usedH += measureBlockHeight(splitResult.fitPart, pageEls[currentPageIdx]);
          }
          if (splitResult.remainingPart) {
            // Unsplittable block that can't fit even on an empty page:
            if (!splitResult.fitPart && splitResult.remainingPart === block) {
              currentPageFlow.appendChild(block);
              usedH += blockH;
              blockIdx++;
              continue;
            }
            allBlocks.splice(blockIdx, 1, splitResult.remainingPart);
            continue;
          }
          blockIdx++;
        } else if (usedH + blockH > bodyHPx + 1) {
          // Previous page is FULL -> create / move to the next page
          currentPageIdx++;
          ensurePage(currentPageIdx);
          currentPageFlow = pageEls[currentPageIdx].querySelector('.doc-flow');
          usedH = 0;
          currentPageFlow.appendChild(block);
          usedH += blockH;
          blockIdx++;
        } else {
          currentPageFlow.appendChild(block);
          usedH += blockH;
          blockIdx++;
        }
      }

      // NOTE: no automatic page removal here — empty pages are kept until
      // the user presses Backspace/Delete on them (MS Word style).

      updateAllPageNumbers();

      // Restore caret
      let restored = false;
      if (wCaret && wCaret.el && wCaret.el.isConnected && isInFlow(wCaret.el)) {
        setCaretOffsetInBlock(wCaret.el, wCaret.offset);
        activePageIndex = pageIndexOfEl(wCaret.el);
        restored = true;
      } else if (wStart && wEnd && wStart.el && wEnd.el &&
                 wStart.el.isConnected && wEnd.el.isConnected &&
                 isInFlow(wStart.el) && isInFlow(wEnd.el)) {
        setSelectionInBlocks(wStart.el, wStart.offset, wEnd.el, wEnd.offset);
        activePageIndex = pageIndexOfEl(wStart.el);
        restored = true;
      }
      if (!restored) {
        updateActivePageFromCaret();
        restoreCaretContext(collectAllBlocks());
      }
      if (pageEls[activePageIndex]) {
        docFlowEl = pageEls[activePageIndex].querySelector('.doc-flow');
        docBodyEl = pageEls[activePageIndex].querySelector('.page-body');
      }

      restoreScrollAnchor();
      updateStatus();

    } finally {
      isRepaginating = false;
      if (repaginationScheduled) {
        repaginationScheduled = false;
        requestAnimationFrame(() => paginate());
      }
    }
  }

  function measureBlockHeight(block, pageEl) {
    const flow = pageEl.querySelector('.doc-flow');
    const wasInDOM = block.parentNode === flow;

    if (!wasInDOM) {
      flow.appendChild(block);
    }
    void block.offsetHeight;

    const rect = block.getBoundingClientRect();
    const cs = getComputedStyle(block);
    const mt = parseFloat(cs.marginTop) || 0;
    const mb = parseFloat(cs.marginBottom) || 0;
    const h = rect.height + mt + mb;

    if (!wasInDOM) {
      flow.removeChild(block);
    }
    return h;
  }

  function ensurePage(idx) {
    while (pageEls.length <= idx) {
      const ws = document.getElementById('workspaceInner');
      const newPage = createPageElement(pageEls.length);
      ws.appendChild(newPage);
      pageEls.push(newPage);
    }
    applyHeaderFooterVisibility();
  }

  function updateAllPageNumbers() {
    const hHTML = headerSource ? headerSource.innerHTML : '';
    const fHTML = footerSource ? footerSource.innerHTML : '';
    pageEls.forEach((pg, i) => {
      if (i > 0 && headerSource && footerSource) {
        const h = pg.querySelector('.page-header .hf-area');
        const f = pg.querySelector('.page-footer .hf-area');
        if (h) {
          h.innerHTML = processHFHTML(hHTML, i);
          if (h.textContent.trim() !== '') h.classList.remove('empty-hf'); else h.classList.add('empty-hf');
        }
        if (f) {
          f.innerHTML = processHFHTML(fHTML, i);
          if (f.textContent.trim() !== '') f.classList.remove('empty-hf'); else f.classList.add('empty-hf');
        }
      }
      const pn = pg.querySelector('.page-num-display');
      if (pn) pn.textContent = 'Page ' + (i + 1) + ' of ' + pageEls.length;
    });
  }

  /* --- Block splitting for tall blocks --- */
  function splitBlock(block, availH, pageEl, fullBodyH) {
    if (block.tagName === 'P' || block.tagName === 'LI' || block.tagName === 'DIV') {
      return splitParagraph(block, availH, pageEl, fullBodyH);
    }
    // Unsplittable — return the original block so its identity is preserved
    return { fitPart: null, remainingPart: block };
  }

  function splitParagraph(block, availH, pageEl, fullBodyH) {
    const flow = pageEl.querySelector('.doc-flow');

    const wasInDOM = block.parentNode === flow;
    if (!wasInDOM) flow.appendChild(block);
    void block.offsetHeight;

    const fullText = block.textContent;
    if (fullText.length === 0) {
      if (!wasInDOM) flow.removeChild(block);
      return { fitPart: null, remainingPart: null };
    }

    let lo = 0, hi = fullText.length;
    let bestFit = 0;
    const origHTML = block.innerHTML;

    while (lo <= hi && hi - lo > 1) {
      const mid = Math.floor((lo + hi) / 2);
      block.textContent = fullText.substring(0, mid);
      void block.offsetHeight;
      const h = block.getBoundingClientRect().height + (parseFloat(getComputedStyle(block).marginBottom) || 0);
      if (h <= availH) {
        bestFit = mid;
        lo = mid;
      } else {
        hi = mid;
      }
    }

    if (bestFit === 0) {
      block.textContent = fullText.substring(0, Math.min(20, fullText.length));
      void block.offsetHeight;
      const h = block.getBoundingClientRect().height;
      if (h <= availH + 5) {
        bestFit = Math.min(20, fullText.length);
      }
    }

    if (bestFit === 0) {
      block.innerHTML = origHTML;
      if (!wasInDOM) flow.removeChild(block);
      return { fitPart: null, remainingPart: block };
    }

    let splitAt = bestFit;
    if (splitAt < fullText.length) {
      while (splitAt > 0 && fullText[splitAt] !== ' ' && fullText[splitAt] !== '\n') {
        splitAt--;
      }
      if (splitAt === 0) {
        splitAt = bestFit;
      }
    }

    const fitPart = block.cloneNode(false);
    fitPart.textContent = fullText.substring(0, splitAt).replace(/\s+$/, '');

    const remainingPart = block.cloneNode(false);
    remainingPart.textContent = fullText.substring(splitAt).replace(/^\s+/, '');

    block.innerHTML = origHTML;
    if (!wasInDOM) flow.removeChild(block);

    if (fitPart.textContent.length === 0) {
      return { fitPart: null, remainingPart: remainingPart };
    }
    if (remainingPart.textContent.length === 0) {
      return { fitPart: fitPart, remainingPart: null, splitAt: splitAt };
    }

    return { fitPart: fitPart, remainingPart: remainingPart, splitAt: splitAt };
  }

  /* ================================================================
     PAGE REMOVAL (MS Word style)
     A page is removed ONLY when the user presses Backspace/Delete
     while the page is empty. Never removed automatically.
     ================================================================ */
  function isFlowEmpty(flow) {
    if (!flow) return true;
    if (flow.querySelector('img, table, hr, ul, ol')) return false;
    return flow.textContent.trim() === '';
  }

  function removePage(idx) {
    if (idx <= 0 || pageEls.length <= 1) return;
    const prevFlow = pageEls[idx - 1].querySelector('.doc-flow');
    const pg = pageEls[idx];

    pageEls.splice(idx, 1);
    pg.remove();

    pageEls.forEach((p, i) => { p.dataset.pageIndex = String(i); });

    activePageIndex = idx - 1;
    docFlowEl = prevFlow;
    docBodyEl = prevFlow.parentElement;

    focusFlowEnd(prevFlow);

    updateAllPageNumbers();
    updateStatus();
    pushUndo();
    schedulePaginate();
  }

  function caretCharOffsetInFlow(flow) {
    const sel = window.getSelection();
    if (!sel.rangeCount) return -1;
    const r = sel.getRangeAt(0);
    if (!r.collapsed) return -1;
    const pre = document.createRange();
    pre.selectNodeContents(flow);
    try { pre.setEnd(r.startContainer, r.startOffset); } catch (e) { return -1; }
    return pre.toString().length;
  }

  function flowHasBlock(flow) {
    return !!flow.querySelector('p, h1, h2, h3, ul, ol, div, img, table');
  }

  function focusFlowEnd(flow) {
    if (!flowHasBlock(flow)) {
      const p = document.createElement('p');
      p.innerHTML = '<br>';
      flow.appendChild(p);
    }
    flow.focus();
    const range = document.createRange();
    range.selectNodeContents(flow);
    range.collapse(false);
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
  }

  function focusFlowStart(flow) {
    if (!flowHasBlock(flow)) {
      const p = document.createElement('p');
      p.innerHTML = '<br>';
      flow.appendChild(p);
    }
    flow.focus();
    const range = document.createRange();
    range.setStart(flow.firstChild, 0);
    range.collapse(true);
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
  }

  /* Clicking/focusing an empty page inserts a paragraph mark (like Word)
     so the user can type there immediately. */
  function ensureFlowHasBlock(flow) {
    if (flowHasBlock(flow)) return;
    const p = document.createElement('p');
    p.innerHTML = '<br>';
    flow.appendChild(p);
    try {
      const range = document.createRange();
      range.selectNodeContents(p);
      range.collapse(true);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
    } catch (e) {}
    schedulePaginate();
  }

  /* ================================================================
     SCROLL ANCHOR
     ================================================================ */
  function saveScrollAnchor() {
    const ws = document.getElementById('workspace');
    if (!ws) return;
    const wsRect = ws.getBoundingClientRect();
    const centerY = wsRect.top + wsRect.height / 2;
    for (let i = 0; i < pageEls.length; i++) {
      const r = pageEls[i].getBoundingClientRect();
      if (centerY >= r.top && centerY <= r.bottom) {
        scrollAnchor = { pageIdx: i, yRatio: (centerY - r.top) / r.height };
        return;
      }
    }
    scrollAnchor = { pageIdx: 0, yRatio: 0 };
  }

  function restoreScrollAnchor() {
    if (!scrollAnchor) return;
    const target = pageEls[Math.min(scrollAnchor.pageIdx, pageEls.length - 1)];
    if (!target) return;
    const r = target.getBoundingClientRect();
    const ws = document.getElementById('workspace');
    if (!ws) return;
    const wsRect = ws.getBoundingClientRect();
    const targetY = r.top + r.height * scrollAnchor.yRatio;
    const desiredTop = wsRect.top + wsRect.height / 2;
    ws.scrollTop += (targetY - desiredTop);
  }

  /* ================================================================
     DOCUMENT EVENT BINDING
     ================================================================ */
  function bindDocEvents() {
    const ws = document.getElementById('workspace');
    if (!ws) return;

    ws.addEventListener('input', onDocInput, true);
    ws.addEventListener('keydown', onDocKeydown, true);
    ws.addEventListener('paste', onDocPaste, true);
    ws.addEventListener('focusin', onDocFocusIn, true);
    ws.addEventListener('click', onDocClick, true);
    ws.addEventListener('mouseup', updateCaretInfo, true);
    ws.addEventListener('keyup', updateCaretInfo, true);

    if (window.ResizeObserver) {
      const ro = new ResizeObserver(() => {
        schedulePaginate();
      });
      ro.observe(ws);
    }

    ws.addEventListener('scroll', updatePageIndicator);
  }

  function onDocInput(e) {
    const target = e.target;
    if (target.classList && target.classList.contains('hf-area')) {
      syncHeaderFooter();
      if (window.DocFlow && window.DocFlow.setModified) window.DocFlow.setModified(true);
      if (window.DocFlow && window.DocFlow.triggerAutoSaveTimer) window.DocFlow.triggerAutoSaveTimer();
      return;
    }
    if (!target.classList || !target.classList.contains('doc-flow')) return;

    updateEmptyState(target);
    schedulePaginate();
    updateWordCount();

    if (window.DocFlow && window.DocFlow.setModified) window.DocFlow.setModified(true);
    if (window.DocFlow && window.DocFlow.triggerAutoSaveTimer) window.DocFlow.triggerAutoSaveTimer();
  }

  function updateEmptyState(flow) {
    const pageEl = flow.closest('.page');
    if (!pageEl || pageEl.dataset.pageIndex !== '0') {
      flow.removeAttribute('data-empty');
      return;
    }
    const blocks = collectAllBlocks();
    const hasContent = blocks.some(b => b.textContent.trim() !== '' || b.querySelector('img, table, hr'));
    flow.dataset.empty = hasContent ? 'false' : 'true';
  }

  function onDocKeydown(e) {
    const target = e.target;
    if (target.classList && target.classList.contains('hf-area')) {
      if (e.key === 'Enter' && !e.shiftKey) {
        e.preventDefault();
        document.execCommand('insertLineBreak');
      }
      return;
    }
    if (!target.classList || !target.classList.contains('doc-flow')) return;

    const pageEl = target.closest('.page');
    const idx = pageEl ? pageEls.indexOf(pageEl) : -1;

    if (e.key === 'Backspace' || e.key === 'Delete') {

      // Empty page + Backspace/Delete -> remove the page (never page 1)
      if (idx > 0 && isFlowEmpty(target)) {
        e.preventDefault();
        removePage(idx);
        return;
      }

      // Backspace at the very start of a page -> jump to end of previous page
      if (e.key === 'Backspace' && idx > 0 && caretCharOffsetInFlow(target) === 0) {
        e.preventDefault();
        focusFlowEnd(pageEls[idx - 1].querySelector('.doc-flow'));
        schedulePaginate();
        return;
      }

      // Delete at the very end of a page -> jump to start of next page
      if (e.key === 'Delete' && idx > -1 && idx < pageEls.length - 1 &&
          caretCharOffsetInFlow(target) === target.textContent.length) {
        e.preventDefault();
        focusFlowStart(pageEls[idx + 1].querySelector('.doc-flow'));
        schedulePaginate();
        return;
      }

      return;
    }

    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      document.execCommand('insertParagraph', false);
      schedulePaginate();
      return;
    }

    if (e.ctrlKey || e.metaKey) {
      if (e.key === 'z' && !e.shiftKey) {
        e.preventDefault();
        doUndo();
        return;
      }
      if ((e.key === 'z' && e.shiftKey) || e.key === 'y') {
        e.preventDefault();
        doRedo();
        return;
      }
    }

    setTimeout(() => schedulePaginate(), 0);
  }

  function onDocPaste(e) {
    const target = e.target;
    if (target.classList && target.classList.contains('hf-area')) {
      return;
    }
    if (!target.classList || !target.classList.contains('doc-flow')) return;

    e.preventDefault();
    const items = e.clipboardData || window.clipboardData;
    if (!items) return;

    const html = items.getData('text/html');
    const text = items.getData('text/plain');

    if (html) {
      const cleaned = cleanPastedHTML(html);
      document.execCommand('insertHTML', false, cleaned);
    } else if (text) {
      const paragraphs = text.split(/\n/);
      let html2 = '';
      paragraphs.forEach((para, i) => {
        if (i > 0) html2 += '</p><p>';
        html2 += escapeHTML(para);
      });
      if (paragraphs.length > 1) {
        html2 = '<p>' + html2 + '</p>';
        document.execCommand('insertHTML', false, html2);
      } else {
        document.execCommand('insertText', false, text);
      }
    }

    schedulePaginate();
    updateWordCount();
    if (window.DocFlow && window.DocFlow.setModified) window.DocFlow.setModified(true);
    if (window.DocFlow && window.DocFlow.triggerAutoSaveTimer) window.DocFlow.triggerAutoSaveTimer();
  }

  function cleanPastedHTML(html) {
    const temp = document.createElement('div');
    temp.innerHTML = html;

    const unwanted = temp.querySelectorAll('meta, style, script, link, o\\:p, v\\:shape, v\\:shapetype, span[lang]');
    unwanted.forEach(el => el.remove());

    const all = temp.querySelectorAll('*');
    all.forEach(el => {
      if (el.className && typeof el.className === 'string') {
        el.className = el.className.split(/\s+/).filter(c => !c.startsWith('Mso')).join(' ');
        if (el.className === '') el.removeAttribute('class');
      }
      if (el.style && el.style.cssText) {
        const cleanedStyle = el.style.cssText.split(';').filter(s => {
          const prop = s.split(':')[0].trim().toLowerCase();
          return !prop.startsWith('mso') && prop !== '';
        }).join(';');
        if (cleanedStyle) {
          el.setAttribute('style', cleanedStyle);
        } else {
          el.removeAttribute('style');
        }
      }
      Array.from(el.attributes).forEach(attr => {
        if (attr.name.startsWith('o:') || attr.name.startsWith('v:') ||
            attr.name.startsWith('x:') || attr.name.startsWith('w:')) {
          el.removeAttribute(attr.name);
        }
      });
    });
    temp.querySelectorAll('div').forEach(div => {
      const p = document.createElement('p');
      while (div.firstChild) p.appendChild(div.firstChild);
      div.parentNode.replaceChild(p, div);
    });

    return temp.innerHTML;
  }

  function escapeHTML(s) {
    return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  function onDocFocusIn(e) {
    const target = e.target;
    if (target.classList && target.classList.contains('doc-flow')) {
      ensureFlowHasBlock(target);
      updateEmptyState(target);
    }
  }

  function onDocClick(e) {
    const target = e.target;
    if (target.classList && target.classList.contains('hf-area')) {
      if (target.dataset.pageIndex !== '0') {
        e.preventDefault();
        const region = target.dataset.region;
        const source = pageEls[0].querySelector('.page-' + region + ' .hf-area');
        if (source) {
          source.focus();
          const range = document.createRange();
          range.selectNodeContents(source);
          range.collapse(false);
          const sel = window.getSelection();
          sel.removeAllRanges();
          sel.addRange(range);
        }
      }
      return;
    }
    const flow = target.closest ? target.closest('.doc-flow') : null;
    if (flow) ensureFlowHasBlock(flow);
  }

  /* ================================================================
     PAGINATION SCHEDULING (debounced)
     ================================================================ */
  let paginateTimer = null;
  function schedulePaginate() {
    if (isRepaginating) {
      repaginationScheduled = true;
      return;
    }
    if (paginateTimer) clearTimeout(paginateTimer);
    paginateTimer = setTimeout(() => {
      paginateTimer = null;
      paginate();
    }, 30);
  }

  /* ================================================================
     CARET INFO (status bar)
     ================================================================ */
  function updateCaretInfo() {
    const sel = window.getSelection();
    const caretEl = document.getElementById('caretInfo');
    const lineCountEl = document.getElementById('lineCount');
    if (!sel || !sel.rangeCount) {
      if (caretEl) caretEl.textContent = '';
      return;
    }
    const range = sel.getRangeAt(0);
    const node = range.startContainer;
    if (node && node.nodeType === 3) {
      const text = node.textContent.substring(0, range.startOffset);
      const lines = text.split('\n');
      const line = lines.length;
      const col = lines[lines.length - 1].length + 1;
      const str = `Line ${line}, Col ${col}`;
      if (caretEl) caretEl.textContent = str;
      if (lineCountEl) lineCountEl.textContent = `Ln ${line}, Col ${col}`;
    }
  }

  /* ================================================================
     KEYBOARD SHORTCUTS
     ================================================================ */
  function bindKeyboard() {
    // Handled in onDocKeydown and DocFlow global shortcuts
  }

  /* ================================================================
     UNDO / REDO (Ctrl+Z / Ctrl+Y)
     ================================================================ */
  let undoTimer = null;
  function pushUndo() {
    if (undoTimer) clearTimeout(undoTimer);
    undoTimer = setTimeout(() => {
      const state = captureDocState();
      if (undoStack.length === 0 || undoStack[undoStack.length - 1].html !== state.html) {
        undoStack.push(state);
        if (undoStack.length > MAX_UNDO) undoStack.shift();
        redoStack.length = 0;
      }
    }, 300);
  }

  function captureDocState() {
    const blocks = collectAllBlocks();
    const html = blocks.map(b => b.outerHTML).join('');
    const sel = window.getSelection();
    if (sel && sel.rangeCount) {
      saveCaretContext();
    }
    return { html: html, caret: savedSel };
  }

  function doUndo() {
    if (undoStack.length === 0) return;
    const current = captureDocState();
    redoStack.push(current);
    const state = undoStack.pop();
    restoreDocState(state);
    if (window.DocFlow && window.DocFlow.setModified) window.DocFlow.setModified(true);
  }

  function doRedo() {
    if (redoStack.length === 0) return;
    const current = captureDocState();
    undoStack.push(current);
    const state = redoStack.pop();
    restoreDocState(state);
    if (window.DocFlow && window.DocFlow.setModified) window.DocFlow.setModified(true);
  }

  function restoreDocState(state) {
    pageEls.forEach(pg => {
      const flow = pg.querySelector('.doc-flow');
      if (flow) flow.innerHTML = '';
    });
    docFlowEl = pageEls[0].querySelector('.doc-flow');
    docFlowEl.innerHTML = state.html;
    if (!docFlowEl.children.length) {
      docFlowEl.innerHTML = '<p><br></p>';
    }
    savedSel = state.caret;
    schedulePaginate();
  }

  /* ================================================================
     STATUS BAR
     ================================================================ */
  function updateStatus() {
    const pageInd = document.getElementById('pageIndicator');
    if (pageInd) {
      pageInd.textContent = `Page ${activePageIndex + 1} of ${pageEls.length}`;
    }
    updateWordCount();
    updatePageIndicator();
  }

  function updateWordCount() {
    const blocks = collectAllBlocks();
    const text = blocks.map(b => b.textContent).join(' ');
    const words = text.trim().split(/\s+/).filter(w => w.length > 0).length;
    const wcEl = document.getElementById('wordCount');
    if (wcEl) {
      const numSpan = wcEl.querySelector('.word-num');
      if (numSpan) {
        numSpan.textContent = String(words);
      } else {
        wcEl.textContent = words + ' words';
      }
    }
    const charEl = document.getElementById('charCount');
    if (charEl) {
      charEl.textContent = text.length + ' chars';
    }
  }

  function updatePageIndicator() {
    const ws = document.getElementById('workspace');
    if (!ws) return;
    const wsRect = ws.getBoundingClientRect();
    const centerY = wsRect.top + wsRect.height / 2;
    let current = 0;
    for (let i = 0; i < pageEls.length; i++) {
      const r = pageEls[i].getBoundingClientRect();
      if (centerY >= r.top && centerY < r.bottom) {
        current = i;
        break;
      }
      if (r.top > centerY) {
        current = Math.max(0, i - 1);
        break;
      }
      current = i;
    }
    const pageInd = document.getElementById('pageIndicator');
    if (pageInd) {
      pageInd.textContent = `Page ${current + 1} of ${pageEls.length}`;
    }
  }

  /* ================================================================
     DOCFLOW INTEGRATION API
     ================================================================ */
  function loadDocument(html, settings) {
    init();
    if (settings) {
      if (typeof settings.showHeader !== 'undefined') CONFIG.showHeader = !!settings.showHeader;
      if (typeof settings.showFooter !== 'undefined') CONFIG.showFooter = !!settings.showFooter;
      if (settings.config) Object.assign(CONFIG, settings.config);
      applyConfigToCSS();
    }
    buildPageStructure(html);
    setupHeaderFooter();
    if (settings && settings.header && headerSource) headerSource.innerHTML = settings.header;
    if (settings && settings.footer && footerSource) footerSource.innerHTML = settings.footer;
    applyHeaderFooterVisibility();
    schedulePaginate();
    setTimeout(() => {
      if (docFlowEl) {
        try { docFlowEl.focus(); } catch (_) {}
      }
      pushUndo();
      updateStatus();
    }, 60);
  }

  function getContentHtml() {
    const blocks = collectAllBlocks();
    if (blocks.length === 0) return '<p><br></p>';
    return blocks.map(b => b.outerHTML).join('');
  }

  function getDocxSettings() {
    return {
      showHeader: CONFIG.showHeader,
      showFooter: CONFIG.showFooter,
      header: headerSource ? headerSource.innerHTML : '',
      footer: footerSource ? footerSource.innerHTML : '',
      config: { ...CONFIG }
    };
  }

  /* ================================================================
     PUBLIC APIS
     ================================================================ */
  window.DocEditor = {
    setHeader: setShowHeader,
    setFooter: setShowFooter,
    toggleHeader: () => setShowHeader(!CONFIG.showHeader),
    toggleFooter: () => setShowFooter(!CONFIG.showFooter),
    print: () => window.print(),
    config: CONFIG,
    repaginate: schedulePaginate
  };

  window.DocxEditor = {
    init,
    loadDocument,
    getContentHtml,
    getDocxSettings,
    isActive: () => document.body.classList.contains('docx-mode'),
    focus: () => {
      if (docFlowEl) {
        try { docFlowEl.focus(); } catch (e) {}
      }
    },
    getActiveFlow: () => docFlowEl || (pageEls[0] && pageEls[0].querySelector('.doc-flow')),
    schedulePaginate,
    doUndo,
    doRedo,
    pushUndo,
    CONFIG,
    setHeader: setShowHeader,
    setFooter: setShowFooter,
    toggleHeader: () => setShowHeader(!CONFIG.showHeader),
    toggleFooter: () => setShowFooter(!CONFIG.showFooter)
  };

  window.addEventListener('DOMContentLoaded', () => {
    init();
  });

})(window);
