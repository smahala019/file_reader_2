/**
 * DocFlow — Rich Text Editor & Document Formatting
 */

(function (window) {
  'use strict';

  function getSelectedExcelCells() {
    const container = document.querySelector('.excel-spreadsheet-container');
    if (!container) return [];
    const table = container.querySelector('.excel-grid-table');
    if (!table) return [];
    const cells = Array.from(table.querySelectorAll('td.excel-cell-selected, tr.excel-row-selected td, td.excel-col-selected'));
    if (cells.length > 0) return Array.from(new Set(cells));
    if (window._activeExcelCell && table.contains(window._activeExcelCell)) return [window._activeExcelCell];
    if (document.activeElement && document.activeElement.tagName === 'TD' && table.contains(document.activeElement)) {
      return [document.activeElement];
    }
    return [];
  }
  window.DocFlow = window.DocFlow || {};
  window.DocFlow.getSelectedExcelCells = getSelectedExcelCells;

  const { $, $$, escHtml, showToast, openModal, closeModal } = window.DocFlow.UI;

  let savedSelection = null;
  let autosaveTimer = null;
  let selChangeTimer = null;

  const editor = $('#editor');

  function isDocxActive() {
    return document.body.classList.contains('docx-mode') && !!(window.DocEditor && window.DocEditor.isActive && window.DocEditor.isActive());
  }

  function getDocxWorkspace() {
    return document.getElementById('workspace');
  }

  function getActiveDocRoot() {
    if (isDocxActive()) {
      const flow = window.DocEditor?.getActiveFlow?.();
      if (flow) return flow;
      const ws = getDocxWorkspace();
      if (ws) return ws.querySelector('.doc-flow') || ws;
    }
    return editor;
  }

  function getActiveDocContainer() {
    if (isDocxActive()) {
      return getDocxWorkspace() || getActiveDocRoot();
    }
    return editor;
  }

  function isNodeInActiveDoc(node) {
    if (!node) return false;
    const targetEl = node.nodeType === 1 ? node : node.parentElement;
    if (!targetEl) return false;
    if (isDocxActive()) {
      const ws = getDocxWorkspace();
      return !!(ws && ws.contains(targetEl) && targetEl.closest('.doc-flow, .hf-area'));
    }
    return !!(editor && editor.contains(targetEl));
  }
  const editorWrap = $('#editorWrap');

  // URL Safety validator
  function isUrlSafe(url) {
    return !/^\s*(javascript|vbscript|data)\s*:/i.test(url);
  }

  // Selection Save & Restore
  function saveSelection() {
    try {
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0) {
        const range = sel.getRangeAt(0);
        const docxWs = document.getElementById('workspace');
        if ((editor && (editor.contains(range.commonAncestorContainer) || editor === range.commonAncestorContainer)) ||
            (docxWs && docxWs.contains(range.commonAncestorContainer))) {
          savedSelection = range.cloneRange();
          return savedSelection;
        }
      }
    } catch (e) { }
    return null;
  }

  function restoreSelection() {
    const docxWs = document.getElementById('workspace');
    if (!editor && !docxWs) return false;
    const sel = window.getSelection();
    if (!sel) return false;

    if (savedSelection) {
      try {
        if ((editor && (editor.contains(savedSelection.commonAncestorContainer) || editor === savedSelection.commonAncestorContainer)) ||
            (docxWs && docxWs.contains(savedSelection.commonAncestorContainer))) {
          sel.removeAllRanges();
          sel.addRange(savedSelection);
          return true;
        }
      } catch (e) { }
    }

    // Do NOT forcibly jump caret to top of document during typing or selection (Issue 3)
    return false;
  }

  // Force Caret and Status Bar to Line 1, Column 1 on Document Creation (Issue 3)
  function setCursorToStart() {
    if (document.body.classList.contains('docx-mode') && window.DocEditor && window.DocEditor.focus) {
      window.DocEditor.focus();
      return;
    }
    if (!editor) return;
    try {
      savedSelection = null;
      const sel = window.getSelection();
      if (!sel) return;
      const pre = editor.querySelector('pre.md-code-view, pre.html-code-view');
      const target = pre || editor.querySelector('p, h1, h2, div') || editor;
      const range = document.createRange();
      range.selectNodeContents(target);
      range.collapse(true);
      sel.removeAllRanges();
      sel.addRange(range);
      savedSelection = range.cloneRange();
      updateCursorPos();
    } catch (e) { }
  }

  function isMobileView() {
    return window.innerWidth <= 768 || (window.innerWidth <= 1024 && (window.matchMedia('(pointer: coarse)').matches || ('ontouchstart' in window)));
  }

  function ensureEditableFocusAndSelection() {
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const r = sel.getRangeAt(0);
      if (isNodeInActiveDoc(r.commonAncestorContainer)) {
        savedSelection = r.cloneRange();
        const hostEl = r.commonAncestorContainer.nodeType === 1 ? r.commonAncestorContainer : r.commonAncestorContainer.parentElement;
        const editHost = hostEl?.closest?.('.doc-flow, .hf-area, [contenteditable="true"]') || editor;
        if (editHost && document.activeElement !== editHost && typeof editHost.focus === 'function') {
          try { editHost.focus({ preventScroll: true }); } catch (_) { editHost.focus(); }
          try {
            const s2 = window.getSelection();
            if (!s2.rangeCount || !isNodeInActiveDoc(s2.getRangeAt(0).commonAncestorContainer)) {
              s2.removeAllRanges();
              s2.addRange(savedSelection);
            }
          } catch (_) {}
        }
        return true;
      }
    }
    return false;
  }

  function focusEditor(force = false) {
    if (ensureEditableFocusAndSelection()) {
      return;
    }
    if (document.body.classList.contains('docx-mode') && window.DocEditor) {
      const docxWs = getDocxWorkspace();
      if (savedSelection && docxWs && docxWs.contains(savedSelection.commonAncestorContainer)) {
        const scEl = savedSelection.commonAncestorContainer.nodeType === 1 ? savedSelection.commonAncestorContainer : savedSelection.commonAncestorContainer.parentElement;
        const targetFlow = scEl?.closest?.('.doc-flow, .hf-area') || docxWs.querySelector('.doc-flow');
        if (targetFlow) {
          try { targetFlow.focus({ preventScroll: true }); } catch (_) { targetFlow.focus(); }
          if (restoreSelection()) return;
        }
      }
      if (window.DocEditor.focus) {
        window.DocEditor.focus();
        restoreSelection();
      }
      return;
    }
    if (editor) {
      if (isMobileView() && !force) {
        return;
      }

      // If user has a saved caret position in editor text outside excel container, restore that selection!
      const excelContainer = document.querySelector('.excel-spreadsheet-container');
      const isSavedSelectionOutsideExcel = savedSelection && editor.contains(savedSelection.commonAncestorContainer) && (!excelContainer || !excelContainer.contains(savedSelection.commonAncestorContainer));
      if (isSavedSelectionOutsideExcel) {
        try { editor.focus({ preventScroll: true }); } catch (_) { editor.focus(); }
        restoreSelection();
        return;
      }

      if (excelContainer) {
        if (window._activeExcelCell && excelContainer.contains(window._activeExcelCell)) {
          try { window._activeExcelCell.focus({ preventScroll: true }); } catch (_) { window._activeExcelCell.focus(); }
          return;
        }
        const selCell = excelContainer.querySelector('td.excel-cell-selected');
        if (selCell) {
          window._activeExcelCell = selCell;
          try { selCell.focus({ preventScroll: true }); } catch (_) { selCell.focus(); }
          return;
        }
      }

      // For PowerPoint slide deck mode: focus active slide editable area
      const activeSlide = editor.querySelector('.pptx-slide-wrapper.active-slide') || editor.querySelector('.pptx-slide-card');
      if (document.body.classList.contains('slide-deck-mode') && activeSlide) {
        if (savedSelection) {
          try {
            if (activeSlide.contains(savedSelection.commonAncestorContainer) || editor.contains(savedSelection.commonAncestorContainer)) {
              restoreSelection();
              return;
            }
          } catch (_) {}
        }
        const editable = activeSlide.querySelector('[contenteditable="true"]') || activeSlide;
        try { editable.focus({ preventScroll: true }); } catch (_) { editable.focus(); }
        restoreSelection();
        return;
      }

      try { editor.focus({ preventScroll: true }); } catch (_) { editor.focus(); }
      restoreSelection();
    }
  }

  // Safe Insertion at Caret Position (Guaranteed safe execution across browsers)
  function insertNodeAtCursor(node) {
    if (document.body.classList.contains('reading-mode') || window.DocFlow?.currentMode !== 'edit') return;
    if (document.body.classList.contains('docx-mode') && window.DocEditor && window.DocEditor.getActiveFlow) {
      const activeFlow = window.DocEditor.getActiveFlow();
      if (activeFlow) {
        restoreSelection();
        const sel = window.getSelection();
        let range;
        if (sel && sel.rangeCount > 0) {
          range = sel.getRangeAt(0);
          const docxWs = document.getElementById('workspace');
          if (docxWs && !docxWs.contains(range.commonAncestorContainer)) {
            range = null;
          }
        }
        if (!range) {
          range = document.createRange();
          range.selectNodeContents(activeFlow);
          range.collapse(false);
          if (sel) {
            sel.removeAllRanges();
            sel.addRange(range);
          }
        }
        range.deleteContents();
        range.insertNode(node);
        try {
          range = document.createRange();
          range.setStartAfter(node);
          range.setEndAfter(node);
          if (sel) {
            sel.removeAllRanges();
            sel.addRange(range);
          }
          savedSelection = range.cloneRange();
        } catch (_) {}
        if (window.DocEditor.repaginate) window.DocEditor.repaginate();
        notifyChange();
        return;
      }
    }

    if (!editor) return;
    if (!isMobileView()) {
      editor.focus();
    }
    restoreSelection();

    const sel = window.getSelection();
    let range;

    if (sel && sel.rangeCount > 0) {
      range = sel.getRangeAt(0);
      if (!isNodeInActiveDoc(range.commonAncestorContainer)) {
        range = null;
      }
    }

    if (!range) {
      const fallbackTarget = getActiveDocRoot() || editor;
      range = document.createRange();
      range.selectNodeContents(fallbackTarget);
      range.collapse(false);
      if (sel) {
        sel.removeAllRanges();
        sel.addRange(range);
      }
    }

    range.deleteContents();
    range.insertNode(node);

    // Position cursor immediately after inserted element
    try {
      range = document.createRange();
      range.setStartAfter(node);
      range.setEndAfter(node);
      if (sel) {
        sel.removeAllRanges();
        sel.addRange(range);
      }
      savedSelection = range.cloneRange();
    } catch (e) { }

    notifyChange();
  }

  function insertHtmlAtCursor(html) {
    if (document.body.classList.contains('reading-mode') || window.DocFlow?.currentMode !== 'edit' || !editor) return;
    const isSpecialBlock = /<table|<svg|doc-chart-container|doc-page-break/i.test(html);
    const isExcelDoc = document.body.dataset.mode === 'excel' || !!document.querySelector('#editor .excel-spreadsheet-container');

    const sel = window.getSelection();
    let currentCellUnderCursor = null;
    let nodeUnderCursor = null;
    if (sel && sel.rangeCount > 0) {
      let node = sel.getRangeAt(0).commonAncestorContainer;
      if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;
      if (node && (editor.contains(node) || isNodeInActiveDoc(node))) {
        nodeUnderCursor = node;
        currentCellUnderCursor = node.closest('td, th');
      }
    }
    if (!nodeUnderCursor && savedSelection) {
      let node = savedSelection.commonAncestorContainer;
      if (node && node.nodeType === Node.TEXT_NODE) node = node.parentElement;
      if (node && (editor.contains(node) || isNodeInActiveDoc(node))) {
        nodeUnderCursor = node;
        currentCellUnderCursor = node.closest('td, th');
      }
    }

    // Only target activeCell if cursor/selection is actually inside that cell,
    // or if in dedicated Excel mode where no outside text cursor exists
    let activeCell = null;
    if (currentCellUnderCursor && currentCellUnderCursor.tagName === 'TD') {
      activeCell = currentCellUnderCursor;
    } else if (isExcelDoc && !nodeUnderCursor && window._activeExcelCell && document.body.contains(window._activeExcelCell)) {
      activeCell = window._activeExcelCell;
    }

    if (activeCell && !isSpecialBlock) {
      saveSnapshot();
      if (!isMobileView()) {
        try { activeCell.focus(); } catch (_) { }
      }
      const temp = document.createElement('div');
      temp.innerHTML = html;
      const textToInsert = (temp.textContent || temp.innerText || html).trim();
      if (sel && sel.rangeCount && activeCell.contains(sel.getRangeAt(0).commonAncestorContainer)) {
        try {
          document.execCommand('insertText', false, textToInsert);
        } catch (_) {
          activeCell.textContent = (activeCell.textContent ? activeCell.textContent + ' ' : '') + textToInsert;
        }
      } else {
        activeCell.textContent = textToInsert;
      }
      const formulaInput = document.getElementById('excelFormulaInput');
      if (formulaInput) formulaInput.value = activeCell.textContent;
      notifyChange();
      return activeCell;
    }

    const excelContainer = document.querySelector('.excel-spreadsheet-container');
    if (excelContainer && isSpecialBlock) {
      saveSnapshot();
      const fragment = document.createRange().createContextualFragment(html);
      excelContainer.parentNode.insertBefore(fragment, excelContainer.nextSibling);
      notifyChange();
      return null;
    }

    saveSnapshot();
    const selBeforeFocus = window.getSelection();
    const ancNow = selBeforeFocus && selBeforeFocus.rangeCount > 0 ? selBeforeFocus.getRangeAt(0).commonAncestorContainer : null;
    const ancElNow = ancNow ? (ancNow.nodeType === Node.TEXT_NODE ? ancNow.parentElement : ancNow) : null;
    const curInsideDocxFlow = isDocxActive() && !!ancElNow?.closest?.('.doc-flow');

    if (isDocxActive()) {
      const savedAncEl = savedSelection
        ? (savedSelection.commonAncestorContainer?.nodeType === Node.TEXT_NODE ? savedSelection.commonAncestorContainer.parentElement : savedSelection.commonAncestorContainer)
        : null;
      const targetFlow = (curInsideDocxFlow ? ancElNow.closest('.doc-flow') : null)
        || (savedAncEl && isNodeInActiveDoc(savedAncEl) ? savedAncEl.closest?.('.doc-flow') : null)
        || window.DocEditor?.getActiveFlow?.();
      if (targetFlow) {
        window.DocEditor?.setActiveFlow?.(targetFlow);
        if (!curInsideDocxFlow) {
          if (savedSelection && targetFlow.contains(savedSelection.commonAncestorContainer)) {
            restoreSelection();
          } else {
            try { targetFlow.focus({ preventScroll: true }); } catch (_) { targetFlow.focus(); }
            const endR = document.createRange();
            const lastBlk = targetFlow.lastElementChild || targetFlow;
            endR.selectNodeContents(lastBlk);
            endR.collapse(false);
            selBeforeFocus?.removeAllRanges();
            selBeforeFocus?.addRange(endR);
            savedSelection = endR.cloneRange();
          }
        }
      }
    } else if (!isMobileView()) {
      focusEditor();
    } else {
      restoreSelection();
    }

    if (isDocxActive() && /doc-page-break/i.test(html)) {
      const selPB = window.getSelection();
      const activeFlowPB = (selPB && selPB.rangeCount > 0
        ? (selPB.getRangeAt(0).commonAncestorContainer.nodeType === 3 ? selPB.getRangeAt(0).commonAncestorContainer.parentElement : selPB.getRangeAt(0).commonAncestorContainer)?.closest?.('.doc-flow')
        : null) || window.DocEditor?.getActiveFlow?.();
      if (activeFlowPB) {
        const rangePB = selPB && selPB.rangeCount > 0 ? selPB.getRangeAt(0) : null;
        let curBlk = rangePB ? (rangePB.startContainer.nodeType === 3 ? rangePB.startContainer.parentElement : rangePB.startContainer)?.closest?.('.doc-flow > *') : null;
        if (!curBlk || curBlk.parentElement !== activeFlowPB) {
          curBlk = activeFlowPB.lastElementChild;
        }
        const pbFrag = document.createRange().createContextualFragment(html);
        const pbEl = pbFrag.querySelector('.doc-page-break') || (() => {
          const d = document.createElement('div');
          d.className = 'doc-page-break';
          d.contentEditable = 'false';
          d.innerHTML = '<div class="doc-page-break-line"><span>Page Break</span></div>';
          return d;
        })();

        let nextP = null;
        if (rangePB && curBlk && curBlk.contains(rangePB.startContainer) && !curBlk.classList.contains('doc-page-break')) {
          const tailR = document.createRange();
          tailR.setStart(rangePB.endContainer, rangePB.endOffset);
          tailR.setEnd(curBlk, curBlk.childNodes.length);
          const tailFrag = tailR.extractContents();
          const tailText = (tailFrag.textContent || '').replace(/[\u200B\s]/g, '');
          if (tailText || tailFrag.querySelector('img, svg, table')) {
            nextP = document.createElement('p');
            nextP.appendChild(tailFrag);
          }
          if (!curBlk.textContent.replace(/[\u200B\s]/g, '') && !curBlk.querySelector('img, svg, table, br')) {
            curBlk.innerHTML = '<br>';
          }
        }
        if (!nextP) {
          nextP = document.createElement('p');
          nextP.innerHTML = '<br>';
          const wpEl = document.getElementById('wordpageApp');
          if (wpEl?.dataset?.docxFontPt) nextP.style.fontSize = wpEl.dataset.docxFontPt + 'pt';
        }

        if (curBlk && curBlk.parentNode === activeFlowPB) {
          curBlk.after(pbEl, nextP);
        } else {
          activeFlowPB.appendChild(pbEl);
          activeFlowPB.appendChild(nextP);
        }

        const rStart = document.createRange();
        const tw = document.createTreeWalker(nextP, NodeFilter.SHOW_TEXT, null);
        const fTn = tw.nextNode();
        if (fTn) rStart.setStart(fTn, 0);
        else rStart.setStart(nextP, 0);
        rStart.collapse(true);
        if (selPB) {
          selPB.removeAllRanges();
          selPB.addRange(rStart);
          savedSelection = rStart.cloneRange();
        }
        window.DocEditor?.repaginate?.(true);
        notifyChange();
        return nextP;
      }
    }

    let inserted = false;
    try {
      inserted = document.execCommand('insertHTML', false, html);
    } catch (e) {
      inserted = false;
    }
    if (!inserted) {
      const fragment = document.createRange().createContextualFragment(html);
      const lastNode = fragment.lastChild;
      insertNodeAtCursor(fragment);
      notifyChange();
      return lastNode;
    }
    // Collapse selection to end of inserted content (Issue 2)
    const curSel = window.getSelection();
    if (curSel && curSel.rangeCount > 0) {
      const r = curSel.getRangeAt(0);
      r.collapse(false);
      savedSelection = r.cloneRange();
    }
    if (document.body.classList.contains('docx-mode') && window.DocEditor?.repaginate) {
      window.DocEditor.repaginate();
    }
    notifyChange();
    return null;
  }

  function getDocFormatKind(targetNode = null) {
    if (window.DocFlow?.isExcelExtensionDoc?.() || document.body.dataset.mode === 'excel' || document.querySelector('.excel-spreadsheet-container')) {
      return 'excel';
    }
    if (window.DocFlow?.isPptxDocument?.() || document.body.classList.contains('slide-deck-mode')) {
      return 'pptx';
    }
    if (window.DocFlow?.isPdfExtensionDoc?.()) {
      return 'pdf';
    }
    if (targetNode && targetNode.closest?.('.doc-flow')) {
      return 'docx';
    }
    if (document.body.classList.contains('docx-mode')) {
      return 'docx';
    }
    const activeTab = window.DocFlow?.UI?.Tabs?.get?.(window.DocFlow?.UI?.Tabs?.activeId);
    const name = (activeTab?.name || '').toLowerCase();
    const ft = (activeTab?.fileType || activeTab?.type || '').toLowerCase();
    if (targetNode?.closest?.('pre.html-code-view') || editor?.querySelector('pre.html-code-view')) {
      return 'html-code';
    }
    if (targetNode?.closest?.('pre.md-code-view') || editor?.querySelector('pre.md-code-view')) {
      return 'md-code';
    }
    if (name.endsWith('.md') || name.endsWith('.markdown') || ft === 'md' || ft === 'markdown') return 'md';
    if (name.endsWith('.html') || name.endsWith('.htm') || ft === 'html' || ft === 'htm') return 'html';
    if (name.endsWith('.txt') || ft === 'txt') return 'txt';
    return 'doc';
  }

  function extractPlainTextFromHtml(rawHtml) {
    if (!rawHtml) return '';
    const tmp = document.createElement('div');
    tmp.innerHTML = rawHtml;
    tmp.querySelectorAll('script, style, meta, link, title, base, noscript, iframe, object, embed, applet, o\\:p').forEach(el => el.remove());
    tmp.querySelectorAll('br').forEach(br => br.replaceWith('\n'));
    tmp.querySelectorAll('p, div, li, h1, h2, h3, h4, h5, h6, tr, blockquote, pre, section, article, header, footer').forEach(el => {
      if (el.nextSibling) el.appendChild(document.createTextNode('\n'));
    });
    return (tmp.textContent || '').replace(/\u00a0/g, ' ').replace(/\r\n?/g, '\n').replace(/\n{3,}/g, '\n\n');
  }

  function sanitizePastedHtml(rawHtml, rawPlain = '', opts = {}) {
    const mode = opts.mode || getDocFormatKind(opts.target || null);
    if (mode === 'excel' || mode === 'pptx' || mode === 'pdf') {
      return { kind: 'html', content: rawHtml || '' };
    }

    const normalizedPlain = (rawPlain || '').replace(/\r\n?/g, '\n');

    if (mode === 'html-code' || mode === 'md-code') {
      const text = normalizedPlain || extractPlainTextFromHtml(rawHtml);
      return { kind: 'text', content: text };
    }

    const WIDGET_SELECTOR = '.doc-shape-container, .doc-chart-container, .doc-custom-note, .doc-interactive-note, .onenote-sticky-note, .doc-custom-line, .doc-table, .doc-page-break';

    if (mode === 'txt') {
      if (!normalizedPlain.trim() && rawHtml) {
        const probe = document.createElement('div');
        probe.innerHTML = rawHtml;
        const onlyImg = probe.querySelector('img');
        if (onlyImg && !(probe.textContent || '').trim()) {
          onlyImg.removeAttribute('width');
          onlyImg.removeAttribute('height');
          onlyImg.style.cssText = 'max-width:100%;height:auto;display:inline-block;';
          return { kind: 'html', content: onlyImg.outerHTML };
        }
      }
      const text = normalizedPlain || extractPlainTextFromHtml(rawHtml);
      return { kind: 'html', content: escHtml(text).replace(/\n/g, '<br>') };
    }

    if (!rawHtml) {
      if (!normalizedPlain) return { kind: 'html', content: '' };
      if (mode === 'docx') {
        const lines = normalizedPlain.split('\n');
        if (lines.length === 1) return { kind: 'text', content: normalizedPlain };
        return { kind: 'html', content: lines.map(l => l ? `<p>${escHtml(l)}</p>` : '<p><br></p>').join('') };
      }
      return { kind: 'html', content: escHtml(normalizedPlain).replace(/\n/g, '<br>') };
    }

    const temp = document.createElement('div');
    temp.innerHTML = rawHtml;

    // Remove comment nodes
    const commentWalker = document.createTreeWalker(temp, NodeFilter.SHOW_COMMENT);
    const comments = [];
    while (commentWalker.nextNode()) comments.push(commentWalker.currentNode);
    comments.forEach(c => c.remove());

    // Remove dangerous/non-content and MS XML tags
    temp.querySelectorAll('script, style, meta, link, title, base, noscript, iframe, object, embed, applet, form, template').forEach(el => el.remove());
    Array.from(temp.querySelectorAll('*')).forEach(el => {
      if (el.tagName && el.tagName.includes(':')) el.remove();
    });

    // Refresh IDs & remove selection state on all pasted elements
    temp.querySelectorAll('[id]').forEach(el => {
      if (el.closest(WIDGET_SELECTOR) || el.matches(WIDGET_SELECTOR)) {
        const prefix = el.id.split('-')[0] || 'el';
        el.id = `${prefix}-${Date.now()}-${Math.random().toString(36).substring(2, 7)}`;
      } else {
        el.removeAttribute('id');
      }
    });
    temp.querySelectorAll('.df-selected-line, .df-selected-image, .selected, .active').forEach(el => {
      el.classList.remove('df-selected-line', 'df-selected-image', 'selected', 'active');
    });

    // Clean attributes & external styles
    const allowedWidgetClasses = new Set([
      'doc-shape-container', 'doc-chart-container', 'doc-custom-note',
      'doc-interactive-note', 'onenote-sticky-note', 'doc-custom-line',
      'doc-table', 'doc-page-break'
    ]);
    const blockTags = new Set(['P', 'DIV', 'SECTION', 'ARTICLE', 'MAIN', 'ASIDE', 'HEADER', 'FOOTER', 'NAV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'BLOCKQUOTE', 'PRE', 'UL', 'OL', 'LI', 'TABLE', 'FIGCAPTION']);

    Array.from(temp.querySelectorAll('*')).forEach(el => {
      [...el.attributes].forEach(attr => {
        const n = attr.name.toLowerCase();
        if (n.startsWith('on') || ((n === 'href' || n === 'src') && attr.value.trim().toLowerCase().startsWith('javascript:'))) {
          el.removeAttribute(attr.name);
        }
      });

      const isWidget = el.matches(WIDGET_SELECTOR) || !!el.closest(WIDGET_SELECTOR);
      if (isWidget) {
        if (el.matches(WIDGET_SELECTOR)) {
          el.style.maxWidth = '100%';
          el.style.boxSizing = 'border-box';
        }
        return;
      }

      const tag = el.tagName.toUpperCase();
      // Preserve only safe structural attributes on semantic elements
      const keepAttrs = new Set();
      if (tag === 'A') keepAttrs.add('href');
      if (tag === 'IMG') { keepAttrs.add('src'); keepAttrs.add('alt'); }
      if (tag === 'TD' || tag === 'TH') { keepAttrs.add('colspan'); keepAttrs.add('rowspan'); }
      if (tag === 'OL') { keepAttrs.add('start'); keepAttrs.add('type'); }

      // Capture only safe semantic inline styles before stripping style/bgcolor/class
      const st = el.style;
      const safeStyles = [];
      if (st) {
        const fw = (st.fontWeight || '').toLowerCase();
        if (fw === 'bold' || parseInt(fw, 10) >= 600) safeStyles.push('font-weight:bold');
        if ((st.fontStyle || '').toLowerCase() === 'italic') safeStyles.push('font-style:italic');
        const td = (st.textDecorationLine || st.textDecoration || '').toLowerCase();
        if (td.includes('underline')) safeStyles.push('text-decoration:underline');
        else if (td.includes('line-through')) safeStyles.push('text-decoration:line-through');
        if (blockTags.has(tag)) {
          const ta = (st.textAlign || '').toLowerCase();
          if (ta === 'left' || ta === 'center' || ta === 'right' || ta === 'justify') {
            safeStyles.push(`text-align:${ta}`);
          }
        }
      }

      if (el.hasAttribute('class')) {
        const keptCls = Array.from(el.classList).filter(c => allowedWidgetClasses.has(c) || c.startsWith('df-doc-'));
        if (keptCls.length) el.className = keptCls.join(' ');
        else el.removeAttribute('class');
      }

      [...el.attributes].forEach(attr => {
        const n = attr.name.toLowerCase();
        if (n === 'class' || n === 'style') return;
        if (!keepAttrs.has(n)) el.removeAttribute(attr.name);
      });

      if (tag === 'IMG') {
        const w = parseFloat(el.style?.width || '0');
        const h = parseFloat(el.style?.height || '0');
        if ((w > 0 && w <= 2) || (h > 0 && h <= 2)) {
          el.remove();
          return;
        }
        el.setAttribute('style', 'max-width:100%;height:auto;display:inline-block;');
      } else if (tag === 'TABLE') {
        el.setAttribute('style', 'width:100%;max-width:100%;table-layout:fixed;border-collapse:collapse;box-sizing:border-box;');
      } else if (tag === 'TD' || tag === 'TH') {
        safeStyles.push('border:1px solid #cbd5e1', 'padding:5px 8px', 'vertical-align:top', 'overflow-wrap:break-word', 'word-break:break-word');
        el.setAttribute('style', safeStyles.join(';'));
      } else if (tag === 'PRE') {
        el.setAttribute('style', 'white-space:pre-wrap;overflow-wrap:anywhere;word-break:break-word;max-width:100%;box-sizing:border-box;background:rgba(15,23,42,0.04);border:1px solid #e2e8f0;border-radius:4px;padding:8px 10px;');
      } else if (tag === 'CODE') {
        el.setAttribute('style', 'white-space:pre-wrap;overflow-wrap:anywhere;background:rgba(15,23,42,0.05);padding:1px 4px;border-radius:3px;');
      } else if (safeStyles.length) {
        el.setAttribute('style', safeStyles.join(';'));
      } else {
        el.removeAttribute('style');
      }
    });

    // Unwrap <font> and attribute-less <span> bottom-up
    const inlineUnwrapTags = Array.from(temp.querySelectorAll('font, span'));
    for (let i = inlineUnwrapTags.length - 1; i >= 0; i--) {
      const el = inlineUnwrapTags[i];
      if (!el.parentNode || el.closest(WIDGET_SELECTOR)) continue;
      if (el.tagName === 'FONT' || el.attributes.length === 0) {
        while (el.firstChild) el.parentNode.insertBefore(el.firstChild, el);
        el.remove();
      }
    }

    // Split multi-line external <pre> into clean paragraphs in DOCX so pagination holds 38-39 lines/page
    if (mode === 'docx') {
      Array.from(temp.querySelectorAll('pre')).forEach(pre => {
        if (pre.closest(WIDGET_SELECTOR)) return;
        const rawLines = (pre.textContent || '').replace(/\r\n?/g, '\n').split('\n');
        const frag = document.createDocumentFragment();
        rawLines.forEach(line => {
          const p = document.createElement('p');
          if (line.trim() === '') p.innerHTML = '<br>';
          else p.textContent = line;
          frag.appendChild(p);
        });
        pre.replaceWith(frag);
      });
    }

    // Flatten/convert layout wrapper containers bottom-up so DOCX/rich blocks don't trap 50 paragraphs inside 1 div
    const layoutSelector = 'div, section, article, main, aside, header, footer, nav, figure, figcaption';
    const wrappers = Array.from(temp.querySelectorAll(layoutSelector));
    const innerBlockRe = /^(P|DIV|SECTION|ARTICLE|MAIN|ASIDE|HEADER|FOOTER|NAV|H[1-6]|UL|OL|LI|TABLE|BLOCKQUOTE|PRE|HR)$/;
    for (let i = wrappers.length - 1; i >= 0; i--) {
      const el = wrappers[i];
      if (!el.parentNode || el.matches(WIDGET_SELECTOR) || el.closest(WIDGET_SELECTOR)) continue;
      const hasInnerBlocks = Array.from(el.children).some(ch => innerBlockRe.test(ch.tagName) || ch.matches?.(WIDGET_SELECTOR));
      if (hasInnerBlocks) {
        while (el.firstChild) el.parentNode.insertBefore(el.firstChild, el);
        el.remove();
      } else {
        const p = document.createElement('p');
        if (el.getAttribute('style')) p.setAttribute('style', el.getAttribute('style'));
        while (el.firstChild) p.appendChild(el.firstChild);
        if (!p.textContent.trim() && !p.querySelector('img, svg, br')) {
          el.remove();
        } else {
          if (!p.textContent.trim() && !p.querySelector('img, svg')) p.innerHTML = '<br>';
          el.replaceWith(p);
        }
      }
    }

    // Flatten accidentally nested <p> inside <p>
    Array.from(temp.querySelectorAll('p')).forEach(p => {
      if (p.parentElement && p.parentElement.tagName === 'P' && !p.closest(WIDGET_SELECTOR)) {
        const parentP = p.parentElement;
        while (p.firstChild) parentP.insertBefore(p.firstChild, p);
        p.remove();
      }
    });

    if (mode === 'docx') {
      // Ensure top-level inline/text sequences are wrapped in <p> for consistent line-height & pagination
      const topNodes = Array.from(temp.childNodes);
      const hasAnyBlock = topNodes.some(n => n.nodeType === 1 && innerBlockRe.test(n.tagName));
      if (hasAnyBlock) {
        let curP = null;
        topNodes.forEach(n => {
          const isBlock = n.nodeType === 1 && (innerBlockRe.test(n.tagName) || n.matches?.(WIDGET_SELECTOR));
          if (isBlock) {
            curP = null;
          } else {
            if (n.nodeType === 3 && !n.textContent.trim()) {
              if (curP) curP.appendChild(n);
              else n.remove();
              return;
            }
            if (!curP) {
              curP = document.createElement('p');
              temp.insertBefore(curP, n);
            }
            curP.appendChild(n);
          }
        });
      }
    }

    return { kind: 'html', content: temp.innerHTML };
  }

  function insertCleanTextAtCursor(text, explicitTargetRoot = null) {
    if (document.body.classList.contains('reading-mode') || window.DocFlow?.currentMode !== 'edit') return;
    const normalized = (text || '').replace(/\r\n?/g, '\n');
    const targetPre = (explicitTargetRoot && explicitTargetRoot.matches?.('pre.html-code-view, pre.md-code-view'))
      ? explicitTargetRoot
      : editor?.querySelector('pre.html-code-view, pre.md-code-view');

    if (targetPre) {
      saveSnapshot();
      try { targetPre.focus(); } catch (_) { }
      const sel = window.getSelection();
      let range = (sel && sel.rangeCount > 0 && targetPre.contains(sel.getRangeAt(0).commonAncestorContainer))
        ? sel.getRangeAt(0)
        : null;
      if (!range && savedSelection && targetPre.contains(savedSelection.commonAncestorContainer)) {
        range = savedSelection;
      }
      if (!range) {
        range = document.createRange();
        range.selectNodeContents(targetPre);
        range.collapse(false);
      }
      range.deleteContents();
      const tn = document.createTextNode(normalized);
      range.insertNode(tn);
      const after = document.createRange();
      after.setStartAfter(tn);
      after.setEndAfter(tn);
      if (sel) {
        sel.removeAllRanges();
        sel.addRange(after);
      }
      savedSelection = after.cloneRange();
      targetPre.normalize();
      notifyChange();
      return;
    }

    insertHtmlAtCursor(escHtml(normalized).replace(/\n/g, '<br>'));
  }

  // Clear All Formatting (Issue 1.10: Button & Command, across all documents and Excel)
  function isStructuralElement(el) {
    if (!el || el.nodeType !== Node.ELEMENT_NODE) return false;
    const tag = el.tagName.toUpperCase();
    if (['IMG', 'SVG', 'CANVAS', 'VIDEO', 'AUDIO', 'TABLE', 'THEAD', 'TBODY', 'TFOOT', 'TR', 'TH', 'TD', 'HR', 'IFRAME', 'SELECT', 'INPUT', 'BUTTON'].includes(tag)) {
      return true;
    }
    if (el.closest?.('.doc-chart-container, .doc-shape-container, .doc-custom-note, .doc-interactive-note, .onenote-sticky-note, .excel-floating-note, .page-sheet, .editor-page, .pptx-slide-card, .pptx-slide-wrapper, .excel-spreadsheet-container, .df-img-toolbar, .df-resize-handle, .df-img-move-handle, .df-line-move-handle, .df-line-resize-handle, .df-line-plus-btn, .df-line-popover, .df-table-move-handle, .df-table-corner-handle, .excel-note-header, .doc-note-header')) {
      return true;
    }
    if (el.classList && (
      el.classList.contains('doc-chart-container') ||
      el.classList.contains('doc-shape-container') ||
      el.classList.contains('doc-custom-note') ||
      el.classList.contains('doc-custom-line') ||
      el.classList.contains('doc-interactive-note') ||
      el.classList.contains('onenote-sticky-note') ||
      el.classList.contains('page-sheet') ||
      el.classList.contains('editor-page') ||
      el.classList.contains('pptx-slide-card') ||
      el.classList.contains('pptx-slide-wrapper') ||
      el.classList.contains('excel-spreadsheet-container')
    )) {
      return true;
    }
    return false;
  }

  function clearFormatting() {
    if (document.body.classList.contains('reading-mode') || window.DocFlow.currentMode !== 'edit' || !editor) return;

    // Check if in Excel mode with selected or active cells
    const excelContainer = document.querySelector('.excel-spreadsheet-container');
    const excelCells = getSelectedExcelCells();
    if (excelContainer && (excelCells.length > 0 || window._activeExcelCell)) {
      saveSnapshot(true);
      const targetCells = excelCells.length > 0 ? excelCells : [window._activeExcelCell];
      targetCells.forEach(td => {
        if (!td || td.tagName !== 'TD') return;
        // Clear text formatting without stripping cell structure or classes (excel-cell, excel-has-note)
        td.style.fontWeight = 'normal';
        td.style.fontStyle = 'normal';
        td.style.textDecoration = 'none';
        td.style.color = 'var(--text-primary)';
        td.style.backgroundColor = '';
        td.style.fontSize = '';
        td.removeAttribute('data-custom-fill');
        td.querySelectorAll('b, strong, i, em, u, s, strike, font, span[style]').forEach(tag => {
          tag.replaceWith(...tag.childNodes);
        });
      });
      notifyChange();
      saveSnapshot(true);
      updateToolbarState();
      showToast(`Cleared formatting for ${targetCells.length} spreadsheet cell(s)`, 'success');
      return;
    }

    focusEditor();
    saveSnapshot(true);

    try {
      document.execCommand('removeFormat', false, null);
    } catch (e) { }
    try {
      document.execCommand('unlink', false, null);
    } catch (e) { }

    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const range = sel.getRangeAt(0);
      let container = range.commonAncestorContainer;
      if (container.nodeType === Node.TEXT_NODE) container = container.parentElement;

      // Find formatting wrapper tags within selection and safely unwrap them
      const rootToSearch = (!range.collapsed && container) ? container : (getActiveDocRoot() || editor);
      rootToSearch.querySelectorAll('b, strong, i, em, u, s, strike, del, mark, font, sub, sup').forEach(el => {
        if (!isStructuralElement(el) && (range.collapsed || sel.containsNode(el, true))) {
          el.replaceWith(...el.childNodes);
        }
      });

      // Strip character styles from spans or text blocks without touching structural elements
      rootToSearch.querySelectorAll('span, p, h1, h2, h3, h4, h5, h6, li').forEach(el => {
        if (!isStructuralElement(el) && !el.classList?.contains('doc-flow') && !el.classList?.contains('hf-area') && (range.collapsed || sel.containsNode(el, true))) {
          el.style.fontWeight = '';
          el.style.fontStyle = '';
          el.style.textDecoration = '';
          el.style.color = '';
          el.style.backgroundColor = '';
          el.style.fontSize = '';
          el.style.fontFamily = '';
          el.style.letterSpacing = '';
          el.style.textShadow = '';
          el.removeAttribute('face');
          el.removeAttribute('size');
          el.removeAttribute('color');
          if (el.tagName === 'SPAN' && (!el.getAttribute('style') || el.style.length === 0) && (!el.className || el.className.trim() === '')) {
            el.replaceWith(...el.childNodes);
          }
        }
      });
    }
    if (isDocxActive()) window.DocEditor?.repaginate?.();

    const fontSizeInput = $('#fontSizeInput');
    if (fontSizeInput) fontSizeInput.value = '15';
    const fontFamily = $('#fontFamily');
    if (fontFamily) fontFamily.value = "Calibri, sans-serif";
    const fontLabel = $('#fontFamilyLabel');
    if (fontLabel) fontLabel.textContent = "Calibri";
    const fontFamilyInput = $('#fontFamilyInput');
    if (fontFamilyInput) {
      fontFamilyInput.value = 'Calibri';
      fontFamilyInput.style.fontFamily = 'Calibri, sans-serif';
    }

    // Ensure all visual elements, charts, images, shapes, and notes remain interactive with handles intact
    window.DocFlow.ImageManager?.initImageManager?.();

    notifyChange();
    saveSnapshot(true);
    updateToolbarState();
    showToast('Formatting cleared', 'info');
  }

  // Universal Undo / Redo History Stack (Bug 4)
  const undoStack = [];
  const redoStack = [];
  let isUndoRedoing = false;
  let snapshotTimer = null;

  function getCaretOffsetWithin(element) {
    let caretOffset = 0;
    try {
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0) {
        const range = sel.getRangeAt(0);
        if (element.contains(range.endContainer)) {
          const preCaretRange = range.cloneRange();
          preCaretRange.selectNodeContents(element);
          preCaretRange.setEnd(range.endContainer, range.endOffset);
          caretOffset = preCaretRange.toString().length;
        }
      }
    } catch (e) { }
    return caretOffset;
  }

  function setCaretOffsetWithin(element, offset) {
    try {
      const range = document.createRange();
      const sel = window.getSelection();
      let currentOffset = 0;
      let nodeFound = false;

      function traverse(node) {
        if (nodeFound) return;
        if (node.nodeType === Node.TEXT_NODE) {
          const nextOffset = currentOffset + node.length;
          if (offset >= currentOffset && offset <= nextOffset) {
            range.setStart(node, Math.min(offset - currentOffset, node.length));
            range.collapse(true);
            nodeFound = true;
            return;
          }
          currentOffset = nextOffset;
        } else {
          for (let i = 0; i < node.childNodes.length; i++) {
            traverse(node.childNodes[i]);
            if (nodeFound) return;
          }
        }
      }

      traverse(element);
      if (!nodeFound) {
        range.selectNodeContents(element);
        range.collapse(false);
      }
      sel.removeAllRanges();
      sel.addRange(range);
    } catch (e) { }
  }

  function getCurrentDocState() {
    if (!editor) return null;
    const isExcel = !!editor.querySelector('.excel-grid-table');
    const isPpt = !!(window.DocFlow?.isPptxDocument?.());
    let activeCellCoord = null;
    let caretOffset = 0;
    let slideIdx = 0;

    if (isExcel) {
      const activeCell = window._activeExcelCell || editor.querySelector('.excel-grid-table td.excel-cell-focus, .excel-grid-table td.excel-cell-selected');
      activeCellCoord = activeCell?.dataset?.coord || null;
    } else if (isPpt) {
      slideIdx = window.DocFlow?.getCurrentActiveSlideIndex ? window.DocFlow.getCurrentActiveSlideIndex() : 0;
    } else {
      caretOffset = getCaretOffsetWithin(editor);
    }

    return {
      html: editor.innerHTML,
      isExcel,
      isPpt,
      activeCellCoord,
      slideIdx,
      caretOffset
    };
  }

  function saveSnapshot(force = false) {
    if (!editor || isUndoRedoing) return;
    const currentState = getCurrentDocState();
    if (!currentState) return;

    const lastState = undoStack[undoStack.length - 1];
    // Don't push duplicate state unless forced
    if (!force && lastState && lastState.html.length === currentState.html.length && lastState.html === currentState.html && lastState.slideIdx === currentState.slideIdx && lastState.activeCellCoord === currentState.activeCellCoord) {
      return;
    }

    undoStack.push(currentState);
    const maxCap = currentState.html.length > 250000 ? 15 : 60;
    while (undoStack.length > maxCap) undoStack.shift();
    redoStack.length = 0; // Clear redo on new action
    updateUndoRedoUI();
  }

  function debouncedSnapshot(delay = 450) {
    if (isUndoRedoing) return;
    clearTimeout(snapshotTimer);
    snapshotTimer = setTimeout(() => {
      saveSnapshot();
    }, delay);
  }

  function undo() {
    if (document.body.classList.contains('reading-mode')) return false;
    // If in PDF view mode, handle PDF undo
    if (window.DocFlow?.currentMode === 'view' && window.DocFlow?.PDF?.undoPdf) {
      return window.DocFlow.PDF.undoPdf();
    }
    if (window.DocFlow.currentMode !== 'edit' && window.DocFlow.currentMode !== 'empty') return false;

    // First ensure latest current edits are captured on top of undoStack before undoing
    const currentState = getCurrentDocState();
    if (currentState && undoStack.length > 0) {
      const top = undoStack[undoStack.length - 1];
      if (top.html !== currentState.html || top.slideIdx !== currentState.slideIdx) {
        undoStack.push(currentState);
      }
    }

    if (undoStack.length > 1) {
      isUndoRedoing = true;
      // Pop current state and push to redo stack
      const current = undoStack.pop();
      redoStack.push(current);

      const targetState = undoStack[undoStack.length - 1];
      if (targetState && editor) {
        editor.innerHTML = targetState.html;
        notifyChange();
        if (targetState.isExcel || editor.querySelector('.excel-grid-table')) {
          if (window.DocFlow?.setupExcelInteractions) {
            window.DocFlow.setupExcelInteractions();
          }
          const table = editor.querySelector('.excel-grid-table');
          const targetCoord = targetState.activeCellCoord;
          const targetCell = targetCoord ? table?.querySelector(`td[data-coord="${targetCoord}"]`) : (table?.querySelector('tbody td') || null);
          if (targetCell) {
            window._activeExcelCell = targetCell;
            targetCell.focus();
            table.querySelectorAll('td.excel-cell-focus').forEach(c => c.classList.remove('excel-cell-focus'));
            targetCell.classList.add('excel-cell-focus');
            const formulaInput = editor.querySelector('.excel-formula-input');
            const coordBox = editor.querySelector('.excel-coord-box');
            if (formulaInput) formulaInput.value = targetCell.textContent || '';
            if (coordBox) coordBox.value = targetCell.dataset.coord || targetCoord || 'A1';
          }
        } else if (targetState.isPpt || (window.DocFlow?.isPptxDocument?.())) {
          if (window.DocFlow.selectPptSlide) window.DocFlow.selectPptSlide(targetState.slideIdx);
          else if (window.DocFlow.updatePptSidebar) window.DocFlow.updatePptSidebar();
          const activeSlide = editor.querySelector(`.ppt-slide[data-slide-index="${targetState.slideIdx}"]`) || editor.querySelector('.ppt-slide');
          if (activeSlide) {
            const firstEditable = activeSlide.querySelector('[contenteditable="true"]') || activeSlide;
            firstEditable.focus();
          }
        } else {
          editor.focus();
          if (typeof targetState.caretOffset === 'number') {
            setCaretOffsetWithin(editor, targetState.caretOffset);
          }
        }
      }
      isUndoRedoing = false;
      updateToolbarState();
      updateUndoRedoUI();
      showToast('Undo performed', 'info');
      return true;
    } else {
      showToast('Nothing to undo', 'info');
      return false;
    }
  }

  function redo() {
    if (document.body.classList.contains('reading-mode')) return false;
    // If in PDF view mode, handle PDF redo
    if (window.DocFlow?.currentMode === 'view' && window.DocFlow?.PDF?.redoPdf) {
      return window.DocFlow.PDF.redoPdf();
    }
    if (window.DocFlow.currentMode !== 'edit' && window.DocFlow.currentMode !== 'empty') return false;

    if (redoStack.length > 0) {
      isUndoRedoing = true;
      const state = redoStack.pop();
      undoStack.push(state);

      if (state && editor) {
        editor.innerHTML = state.html;
        notifyChange();
        if (state.isExcel || editor.querySelector('.excel-grid-table')) {
          if (window.DocFlow?.setupExcelInteractions) {
            window.DocFlow.setupExcelInteractions();
          }
          const table = editor.querySelector('.excel-grid-table');
          const targetCoord = state.activeCellCoord;
          const targetCell = targetCoord ? table?.querySelector(`td[data-coord="${targetCoord}"]`) : (table?.querySelector('tbody td') || null);
          if (targetCell) {
            window._activeExcelCell = targetCell;
            targetCell.focus();
            table.querySelectorAll('td.excel-cell-focus').forEach(c => c.classList.remove('excel-cell-focus'));
            targetCell.classList.add('excel-cell-focus');
            const formulaInput = editor.querySelector('.excel-formula-input');
            const coordBox = editor.querySelector('.excel-coord-box');
            if (formulaInput) formulaInput.value = targetCell.textContent || '';
            if (coordBox) coordBox.value = targetCell.dataset.coord || targetCoord || 'A1';
          }
        } else if (state.isPpt || (window.DocFlow?.isPptxDocument?.())) {
          if (window.DocFlow.selectPptSlide) window.DocFlow.selectPptSlide(state.slideIdx);
          else if (window.DocFlow.updatePptSidebar) window.DocFlow.updatePptSidebar();
          const activeSlide = editor.querySelector(`.ppt-slide[data-slide-index="${state.slideIdx}"]`) || editor.querySelector('.ppt-slide');
          if (activeSlide) {
            const firstEditable = activeSlide.querySelector('[contenteditable="true"]') || activeSlide;
            firstEditable.focus();
          }
        } else {
          editor.focus();
          if (typeof state.caretOffset === 'number') {
            setCaretOffsetWithin(editor, state.caretOffset);
          }
        }
      }
      isUndoRedoing = false;
      updateToolbarState();
      updateUndoRedoUI();
      showToast('Redo performed', 'info');
      return true;
    } else {
      showToast('Nothing to redo', 'info');
      return false;
    }
  }

  function updateUndoRedoUI() {
    const btnUndo = $('#btnUndo');
    const btnRedo = $('#btnRedo');
    if (btnUndo) {
      const canUndo = (window.DocFlow?.currentMode === 'view')
        ? (window.DocFlow?.PDF?.canUndoPdf?.() || false)
        : (undoStack.length > 1);
      btnUndo.classList.toggle('disabled', !canUndo);
      btnUndo.style.opacity = canUndo ? '1' : '0.45';
    }
    if (btnRedo) {
      const canRedo = (window.DocFlow?.currentMode === 'view')
        ? (window.DocFlow?.PDF?.canRedoPdf?.() || false)
        : (redoStack.length > 0);
      btnRedo.classList.toggle('disabled', !canRedo);
      btnRedo.style.opacity = canRedo ? '1' : '0.45';
    }
  }

  function resetHistoryForTab(content = '', slideIdx = 0) {
    undoStack.length = 0;
    redoStack.length = 0;
    undoStack.push({
      html: content || (editor ? editor.innerHTML : ''),
      slideIdx: slideIdx || 0
    });
    updateUndoRedoUI();
  }

  // Issue 2(a): Official MS Word / PPT / Excel style indent & outdent
  // Adjusts paragraph/line/list-item margin cleanly without wrapping in <blockquote> or containers,
  // and without affecting the whole page or editor container.
  function applyIndentOutdent(direction) {
    if (document.body.classList.contains('reading-mode') || window.DocFlow?.currentMode !== 'edit') return false;
    const isIndent = direction === 'indent';
    const STEP = 28; // 28px standard indent step (clean quarter-inch equivalent)

    // 1. Check if inside Excel table with selected cells
    const excelCells = getSelectedExcelCells();
    if (excelCells.length > 0) {
      excelCells.forEach(cell => {
        const cur = parseInt(cell.style.paddingLeft, 10) || 6;
        const next = isIndent ? cur + 16 : Math.max(6, cur - 16);
        cell.style.paddingLeft = next + 'px';
      });
      return true;
    }

    // 2. Standard Editor & DOCX
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return false;
    const editorEl = getActiveDocContainer() || editor || document.getElementById('editor');
    if (!editorEl) return false;

    const range = sel.getRangeAt(0);

    // Helper: find closest block-level element belonging to editor content
    const findBlock = (node) => {
      let cur = (node && node.nodeType === 3) ? node.parentElement : node;
      while (cur && cur !== editorEl) {
        if (cur.classList && (cur.classList.contains('page-sheet') || cur.classList.contains('editor-page') || cur.classList.contains('doc-flow') || cur.classList.contains('page-body') || cur.classList.contains('page') || cur.classList.contains('hf-area') || cur.id === 'editor' || cur.id === 'workspace')) {
          break;
        }
        const tag = cur.tagName ? cur.tagName.toLowerCase() : '';
        if (['p', 'li', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'pre', 'blockquote', 'td', 'th'].includes(tag)) {
          return cur;
        }
        if (tag === 'div' && (cur.parentElement === editorEl || cur.closest('.doc-flow') || cur.closest('.pptx-slide-card') || cur.closest('.page-sheet') || cur.closest('.editor-page'))) {
          if (!cur.classList.contains('doc-flow') && !cur.classList.contains('page-body') && !cur.classList.contains('page') && !cur.classList.contains('hf-area') && !cur.classList.contains('pptx-slide-card') && !cur.classList.contains('page-sheet') && !cur.classList.contains('editor-page')) {
            return cur;
          }
        }
        cur = cur.parentElement;
      }
      return null;
    };

    const targetBlocks = new Set();

    if (range.collapsed) {
      let b = findBlock(range.startContainer);
      if (!b && editorEl.contains(range.startContainer)) {
        const node = range.startContainer;
        if (node.nodeType === 3 && node.parentNode) {
          const p = document.createElement('p');
          node.parentNode.insertBefore(p, node);
          p.appendChild(node);
          b = p;
        }
      }
      if (b) targetBlocks.add(b);
    } else {
      const walker = document.createTreeWalker(
        range.commonAncestorContainer,
        NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT,
        null
      );
      let curr = walker.currentNode;
      while (curr) {
        if (range.intersectsNode(curr)) {
          const b = findBlock(curr);
          if (b && editorEl.contains(b)) {
            targetBlocks.add(b);
          }
        }
        curr = walker.nextNode();
      }
      if (targetBlocks.size === 0) {
        const b = findBlock(range.startContainer);
        if (b) targetBlocks.add(b);
      }
    }

    if (targetBlocks.size === 0) return false;

    targetBlocks.forEach(blk => {
      const tag = blk.tagName.toLowerCase();
      if (tag === 'td' || tag === 'th') {
        const curPad = parseInt(blk.style.paddingLeft, 10) || 8;
        const nextPad = isIndent ? curPad + 16 : Math.max(8, curPad - 16);
        blk.style.paddingLeft = nextPad + 'px';
        return;
      }

      const curMargin = parseInt(blk.style.marginLeft, 10) || 0;
      const nextMargin = isIndent ? curMargin + STEP : Math.max(0, curMargin - STEP);
      if (nextMargin > 0) {
        blk.style.marginLeft = nextMargin + 'px';
      } else {
        blk.style.marginLeft = '';
      }
    });

    return true;
  }

  // Command Execution
  function execCmd(cmd, value = null) {
    if (document.body.classList.contains('reading-mode')) {
      showToast('Document editing is disabled in Read Mode', 'warning');
      return false;
    }
    if (cmd === 'undo') {
      if (document.body.classList.contains('docx-mode') && window.DocEditor && window.DocEditor.undo) {
        window.DocEditor.undo();
        updateToolbarState();
        return true;
      }
      undo();
      updateToolbarState();
      return true;
    } else if (cmd === 'redo') {
      if (document.body.classList.contains('docx-mode') && window.DocEditor && window.DocEditor.redo) {
        window.DocEditor.redo();
        updateToolbarState();
        return true;
      }
      redo();
      updateToolbarState();
      return true;
    }

    if (window.DocFlow.currentMode !== 'edit') {
      showToast('Open or switch to an editable document first', 'info');
      return false;
    }
    focusEditor();

    const excelCells = getSelectedExcelCells();
    if (excelCells.length > 0) {
      saveSnapshot();
      const targetCell = window._activeExcelCell || excelCells[0];
      const targetComp = window.getComputedStyle(targetCell);

      const targetIsBold = targetCell.style.fontWeight === 'bold' || parseInt(targetComp.fontWeight, 10) >= 600 || !!targetCell.querySelector('strong, b');
      const newBold = !targetIsBold;

      const targetIsItalic = targetCell.style.fontStyle === 'italic' || targetComp.fontStyle === 'italic' || !!targetCell.querySelector('em, i');
      const newItalic = !targetIsItalic;

      const targetHasU = (targetCell.style.textDecoration && targetCell.style.textDecoration.includes('underline')) || targetComp.textDecorationLine.includes('underline') || !!targetCell.querySelector('u');
      const newU = !targetHasU;

      const targetHasS = (targetCell.style.textDecoration && targetCell.style.textDecoration.includes('line-through')) || targetComp.textDecorationLine.includes('line-through') || !!targetCell.querySelector('s, strike, del');
      const newS = !targetHasS;

      excelCells.forEach(cell => {
        const comp = window.getComputedStyle(cell);
        switch (cmd) {
          case 'bold': {
            cell.style.fontWeight = newBold ? 'bold' : 'normal';
            cell.querySelectorAll('strong, b').forEach(el => {
              el.style.fontWeight = newBold ? 'bold' : 'normal';
            });
            break;
          }
          case 'italic': {
            cell.style.fontStyle = newItalic ? 'italic' : 'normal';
            cell.querySelectorAll('em, i').forEach(el => {
              el.style.fontStyle = newItalic ? 'italic' : 'normal';
            });
            break;
          }
          case 'underline': {
            const curS = (cell.style.textDecoration && cell.style.textDecoration.includes('line-through')) || comp.textDecorationLine.includes('line-through') || !!cell.querySelector('s, strike, del');
            const decs = [];
            if (newU) decs.push('underline');
            if (curS) decs.push('line-through');
            cell.style.textDecoration = decs.length ? decs.join(' ') : 'none';
            cell.querySelectorAll('u').forEach(el => {
              el.style.textDecoration = newU ? 'underline' : 'none';
            });
            break;
          }
          case 'strikeThrough': {
            const curU = (cell.style.textDecoration && cell.style.textDecoration.includes('underline')) || comp.textDecorationLine.includes('underline') || !!cell.querySelector('u');
            const decs = [];
            if (curU) decs.push('underline');
            if (newS) decs.push('line-through');
            cell.style.textDecoration = decs.length ? decs.join(' ') : 'none';
            cell.querySelectorAll('s, strike, del').forEach(el => {
              el.style.textDecoration = newS ? 'line-through' : 'none';
            });
            break;
          }
          case 'subscript': {
            const isSub = cell.style.verticalAlign === 'sub' || !!cell.querySelector('sub');
            cell.style.verticalAlign = isSub ? '' : 'sub';
            cell.style.fontSize = isSub ? '' : '0.8em';
            break;
          }
          case 'superscript': {
            const isSup = cell.style.verticalAlign === 'super' || !!cell.querySelector('sup');
            cell.style.verticalAlign = isSup ? '' : 'super';
            cell.style.fontSize = isSup ? '' : '0.8em';
            break;
          }
          case 'justifyLeft':
            cell.style.textAlign = 'left';
            break;
          case 'justifyCenter':
            cell.style.textAlign = 'center';
            break;
          case 'justifyRight':
            cell.style.textAlign = 'right';
            break;
          case 'justifyFull':
            cell.style.textAlign = 'justify';
            break;
          case 'fontName':
            if (value) {
              cell.style.fontFamily = value;
              cell.querySelectorAll('*').forEach(child => child.style.fontFamily = 'inherit');
            }
            break;
          case 'fontSize':
            if (value) {
              const sz = value + (typeof value === 'number' || (!String(value).endsWith('pt') && !String(value).endsWith('px')) ? 'px' : '');
              cell.style.fontSize = sz;
              cell.querySelectorAll('*').forEach(child => child.style.fontSize = 'inherit');
            }
            break;
          case 'foreColor':
            if (value) {
              cell.style.setProperty('color', value, 'important');
              cell.querySelectorAll('*').forEach(child => child.style.setProperty('color', value, 'important'));
            }
            break;
          case 'hiliteColor':
            if (value) {
              const sel = window.getSelection();
              if (sel && !sel.isCollapsed && cell.contains(sel.anchorNode)) {
                try {
                  document.execCommand('styleWithCSS', false, true);
                  document.execCommand('hiliteColor', false, value);
                } catch (e) {
                  document.execCommand('backColor', false, value);
                }
              } else {
                const text = cell.innerHTML;
                if (text && text.trim()) {
                  cell.innerHTML = `<span class="excel-text-highlight" style="background-color: ${value}; padding: 1px 3px; border-radius: 2px;">${text}</span>`;
                }
              }
            }
            break;
          case 'removeFormat':
            cell.style.fontWeight = '';
            cell.style.fontStyle = '';
            cell.style.textDecoration = '';
            cell.style.fontFamily = '';
            cell.style.fontSize = '';
            cell.style.color = '';
            cell.style.backgroundColor = '';
            cell.style.textAlign = '';
            cell.style.verticalAlign = '';
            cell.querySelectorAll('*').forEach(child => {
              child.style.fontWeight = '';
              child.style.fontStyle = '';
              child.style.textDecoration = '';
              child.style.fontFamily = '';
              child.style.fontSize = '';
              child.style.color = '';
              child.style.backgroundColor = '';
            });
            break;
        }
      });
      updateToolbarState();
      notifyChange();
      saveSnapshot();
      return true;
    }

    // Save snapshot before executing formatting command
    saveSnapshot();

    const selectedImg = window.DocFlow.ImageManager?.getSelectedImage?.();
    const activeDocTable = window._activeDocTable || (typeof activeTable !== 'undefined' && activeTable) || (getActiveDocContainer() || editor)?.querySelector('table.df-table-selected');
    const targetVisualElement = selectedImg || activeDocTable;

    if (targetVisualElement && !targetVisualElement.closest('.excel-spreadsheet-container') && (cmd === 'justifyLeft' || cmd === 'justifyCenter' || cmd === 'justifyRight' || cmd === 'justifyFull')) {
      const modeMap = {
        justifyLeft: 'left',
        justifyCenter: 'center',
        justifyRight: 'right',
        justifyFull: 'inline'
      };
      const mode = modeMap[cmd] || 'inline';
      if (window.DocFlow.ImageManager?.setImageWrapMode) {
        window.DocFlow.ImageManager.setImageWrapMode(targetVisualElement, mode);
      } else {
        targetVisualElement.dataset.wrap = mode;
        targetVisualElement.dataset.align = mode;
      }
      updateToolbarState();
      notifyChange();
      saveSnapshot();
      showToast(`Element aligned ${mode}`, 'info');
      return true;
    }

    // Helper: wrap non-collapsed selection if execCommand failed or inside <pre> / custom tags
    function wrapSelectionWithInlineFormat(range, cmdName, val) {
      if (!range || range.collapsed) return false;
      try {
        const tagMap = {
          bold: 'strong',
          italic: 'em',
          underline: 'u',
          strikeThrough: 's',
          subscript: 'sub',
          superscript: 'sup'
        };
        let wrapper;
        if (cmdName === 'foreColor' || cmdName === 'hiliteColor' || cmdName === 'backColor') {
          wrapper = document.createElement('span');
          if (cmdName === 'foreColor') wrapper.style.color = val;
          else wrapper.style.backgroundColor = val;
        } else {
          const tName = tagMap[cmdName];
          if (!tName) return false;
          wrapper = document.createElement(tName);
        }
        const contents = range.extractContents();
        if (cmdName === 'foreColor') {
          contents.querySelectorAll?.('[style*="color"], font[color]').forEach(ch => {
            if (ch.style) ch.style.color = '';
            ch.removeAttribute('color');
          });
        } else if (cmdName === 'hiliteColor' || cmdName === 'backColor') {
          contents.querySelectorAll?.('[style*="background"]').forEach(ch => {
            if (ch.style) ch.style.backgroundColor = '';
          });
        }
        wrapper.appendChild(contents);
        range.insertNode(wrapper);
        const sel = window.getSelection();
        if (sel) {
          const newR = document.createRange();
          newR.selectNodeContents(wrapper);
          sel.removeAllRanges();
          sel.addRange(newR);
          savedSelection = newR.cloneRange();
        }
        return true;
      } catch (_) {
        return false;
      }
    }

    if (cmd === 'indent' || cmd === 'outdent') {
      applyIndentOutdent(cmd);
    } else {
      restoreSelection();
      const selBefore = window.getSelection();
      const rangeBefore = (selBefore && selBefore.rangeCount > 0) ? selBefore.getRangeAt(0) : null;
      const hadRange = !!(rangeBefore && !rangeBefore.collapsed);
      const ancEl = rangeBefore ? (rangeBefore.commonAncestorContainer.nodeType === 1 ? rangeBefore.commonAncestorContainer : rangeBefore.commonAncestorContainer.parentElement) : null;
      const inCodePre = !!ancEl?.closest?.('pre.html-code-view, pre.md-code-view, pre');
      const hostNode = ancEl?.closest?.('.doc-flow, .pptx-slide-card, #editor') || editor;
      const htmlBefore = hadRange && hostNode ? hostNode.innerHTML : '';

      // Keep subscript and superscript mutually exclusive
      if (cmd === 'superscript' || cmd === 'subscript') {
        const oppCmd = cmd === 'superscript' ? 'subscript' : 'superscript';
        const oppTag = cmd === 'superscript' ? 'SUB' : 'SUP';
        try { if (document.queryCommandState(oppCmd)) document.execCommand(oppCmd, false, null); } catch (_) {}
        const sOpp = window.getSelection();
        if (sOpp && sOpp.rangeCount > 0 && !sOpp.getRangeAt(0).collapsed) {
          const rOpp = sOpp.getRangeAt(0);
          const curText = rOpp.toString();
          const cOpp = rOpp.commonAncestorContainer;
          const elOpp = (cOpp.nodeType === 1 ? cOpp : cOpp.parentElement)?.closest?.(oppTag.toLowerCase());
          if (elOpp && hostNode && hostNode.contains(elOpp) && elOpp.textContent.trim() === curText.trim()) {
            const firstChild = elOpp.firstChild;
            const lastChild = elOpp.lastChild;
            elOpp.replaceWith(...elOpp.childNodes);
            if (firstChild && lastChild) {
              const nr = document.createRange();
              nr.setStartBefore(firstChild);
              nr.setEndAfter(lastChild);
              sOpp.removeAllRanges();
              sOpp.addRange(nr);
            }
          } else {
            hostNode?.querySelectorAll?.(oppTag.toLowerCase()).forEach(node => {
              if (sOpp.containsNode(node, false)) node.replaceWith(...node.childNodes);
            });
          }
        }
      }

      const inlineStyleCmds = ['foreColor', 'hiliteColor', 'backColor'];
      let okExec = false;
      try {
        document.execCommand('styleWithCSS', false, inlineStyleCmds.includes(cmd));
        okExec = document.execCommand(cmd, false, value);
      } catch (e) {
        if (cmd === 'hiliteColor') {
          try { okExec = document.execCommand('backColor', false, value); } catch (_) {}
        }
      }

      const isCharCmd = ['bold', 'italic', 'underline', 'strikeThrough', 'subscript', 'superscript', 'foreColor', 'hiliteColor', 'backColor'].includes(cmd);
      if (hadRange && isCharCmd) {
        const htmlAfter = hostNode ? hostNode.innerHTML : '';
        const noEffect = !okExec || (htmlBefore && htmlAfter === htmlBefore) || inCodePre && (cmd === 'superscript' || cmd === 'subscript' || cmd === 'hiliteColor' || cmd === 'backColor');
        if (noEffect) {
          const sCur = window.getSelection();
          const rCur = (sCur && sCur.rangeCount > 0 && !sCur.getRangeAt(0).collapsed) ? sCur.getRangeAt(0) : savedSelection;
          if (rCur && !rCur.collapsed) {
            wrapSelectionWithInlineFormat(rCur, cmd, value);
          }
        } else if (cmd === 'foreColor' && value) {
          // Ensure outer font/span color overrides any nested old inline color in selection
          const sCur = window.getSelection();
          if (sCur && sCur.rangeCount > 0) {
            const cEl = sCur.getRangeAt(0).commonAncestorContainer;
            const host = (cEl.nodeType === 1 ? cEl : cEl.parentElement);
            host?.querySelectorAll?.('font[color], span[style*="color"]').forEach(el => {
              if (sCur.containsNode(el, true)) {
                const parentColor = host.style?.color;
                if (el !== host && parentColor && el.getAttribute('color') !== value) {
                  if (el.tagName === 'FONT') el.setAttribute('color', value);
                  else el.style.color = value;
                }
              }
            });
          }
        }
      }
      saveSelection();
    }
    updateToolbarState();
    notifyChange();
    saveSnapshot();
    if (document.body.classList.contains('docx-mode') && window.DocEditor && window.DocEditor.repaginate) {
      window.DocEditor.repaginate();
    }

    const cmdNames = {
      bold: 'Bold',
      italic: 'Italic',
      underline: 'Underline',
      strikeThrough: 'Strikethrough',
      subscript: 'Subscript',
      superscript: 'Superscript',
      justifyLeft: 'Align Left',
      justifyCenter: 'Align Center',
      justifyRight: 'Align Right',
      justifyFull: 'Justify Full',
      insertUnorderedList: 'Bulleted List',
      insertOrderedList: 'Numbered List',
      indent: 'Increase Indent',
      outdent: 'Decrease Indent'
    };
    if (cmdNames[cmd]) {
      showToast(`${cmdNames[cmd]} applied`, 'info');
    }
    return true;
  }

  // Notify document change (dirty flag & autosave)
  let metricsRafId = null;
  function notifyChange(immediateMetrics = false) {
    if (window.DocFlow) {
      window.DocFlow.setModified(true);
      if (typeof window.DocFlow.triggerAutoSaveTimer === 'function') {
        window.DocFlow.triggerAutoSaveTimer();
      }
    }
    const isLargeDoc = !!(editor && editor.innerHTML.length > 60000);
    if (immediateMetrics || (!isLargeDoc && !metricsRafId)) {
      updateCounts();
      updateCursorPos();
    } else {
      if (metricsRafId) cancelAnimationFrame(metricsRafId);
      metricsRafId = requestAnimationFrame(() => {
        metricsRafId = null;
        updateCounts();
        updateCursorPos();
      });
    }
    if (window.DocFlow.Find) {
      window.DocFlow.Find.scheduleOutlineUpdate();
    }
  }

  function scheduleAutosave() {
    if (window.DocFlow && typeof window.DocFlow.triggerAutoSaveTimer === 'function') {
      window.DocFlow.triggerAutoSaveTimer();
    }
  }

  // Toolbar Button Active States
  function updateToolbarState() {
    const excelCells = getSelectedExcelCells();
    if (excelCells.length > 0) {
      const targetCell = window._activeExcelCell || excelCells[0];
      const comp = window.getComputedStyle(targetCell);
      const hasBoldChild = !!targetCell.querySelector('b, strong');
      const hasItalicChild = !!targetCell.querySelector('i, em');
      const hasUnderlineChild = !!targetCell.querySelector('u');
      const hasStrikeChild = !!targetCell.querySelector('s, strike, del');
      const textDec = (targetCell.style.textDecoration || comp.textDecoration || comp.textDecorationLine || '').toLowerCase();

      const isBold = targetCell.style.fontWeight === 'bold' || parseInt(comp.fontWeight, 10) >= 600 || hasBoldChild;
      const isItalic = targetCell.style.fontStyle === 'italic' || comp.fontStyle === 'italic' || hasItalicChild;
      const isUnderline = textDec.includes('underline') || hasUnderlineChild;
      const isStrike = textDec.includes('line-through') || hasStrikeChild;
      const isSub = targetCell.style.verticalAlign === 'sub' || comp.verticalAlign === 'sub' || !!targetCell.querySelector('sub');
      const isSup = targetCell.style.verticalAlign === 'super' || comp.verticalAlign === 'super' || !!targetCell.querySelector('sup');

      $('.fmt-btn[data-cmd="bold"]')?.classList.toggle('active', isBold);
      $('.fmt-btn[data-cmd="italic"]')?.classList.toggle('active', isItalic);
      $('.fmt-btn[data-cmd="underline"]')?.classList.toggle('active', isUnderline);
      $('.fmt-btn[data-cmd="strikeThrough"]')?.classList.toggle('active', isStrike);
      $('.fmt-btn[data-cmd="subscript"]')?.classList.toggle('active', isSub);
      $('.fmt-btn[data-cmd="superscript"]')?.classList.toggle('active', isSup);

      const align = targetCell.style.textAlign || comp.textAlign || 'left';
      $('.fmt-btn[data-cmd="justifyLeft"]')?.classList.toggle('active', align === 'left' || align === 'start');
      $('.fmt-btn[data-cmd="justifyCenter"]')?.classList.toggle('active', align === 'center');
      $('.fmt-btn[data-cmd="justifyRight"]')?.classList.toggle('active', align === 'right' || align === 'end');
      $('.fmt-btn[data-cmd="justifyFull"]')?.classList.toggle('active', align === 'justify');

      const fSize = parseInt(targetCell.style.fontSize || comp.fontSize, 10);
      const fontSizeInput = $('#fontSizeInput');
      if (fontSizeInput && fSize) fontSizeInput.value = fSize;

      const curFont = (targetCell.style.fontFamily || comp.fontFamily || '').replace(/['"]/g, '').split(',')[0].trim();
      if (curFont) {
        const fontLabel = $('#fontFamilyLabel');
        if (fontLabel) fontLabel.textContent = curFont;
        $$('#fontFamilyPopover .spacing-opt-item').forEach(el => {
          el.classList.toggle('active', el.dataset.name?.toLowerCase() === curFont.toLowerCase());
        });
      }
      return;
    }

    const commands = [
      'bold', 'italic', 'underline', 'strikeThrough', 'subscript', 'superscript',
      'justifyLeft', 'justifyCenter', 'justifyRight', 'justifyFull',
      'insertUnorderedList', 'insertOrderedList'
    ];

    const selState = window.getSelection();
    let selAnc = selState && selState.rangeCount ? selState.getRangeAt(0).startContainer : null;
    if (selAnc && selAnc.nodeType === Node.TEXT_NODE) selAnc = selAnc.parentElement;
    const inActiveSel = !!(selAnc && isNodeInActiveDoc(selAnc));

    commands.forEach(cmd => {
      const btn = $(`.fmt-btn[data-cmd="${cmd}"]`);
      if (btn) {
        let active = false;
        try { active = document.queryCommandState(cmd); } catch (_) {}
        if (!active && inActiveSel && selAnc) {
          if (cmd === 'bold') active = !!selAnc.closest('b, strong') || parseInt(getComputedStyle(selAnc).fontWeight, 10) >= 600;
          else if (cmd === 'italic') active = !!selAnc.closest('i, em') || getComputedStyle(selAnc).fontStyle === 'italic';
          else if (cmd === 'underline') active = !!selAnc.closest('u') || getComputedStyle(selAnc).textDecorationLine.includes('underline');
          else if (cmd === 'strikeThrough') active = !!selAnc.closest('s, strike, del') || getComputedStyle(selAnc).textDecorationLine.includes('line-through');
          else if (cmd === 'subscript') active = !!selAnc.closest('sub') || getComputedStyle(selAnc).verticalAlign === 'sub';
          else if (cmd === 'superscript') active = !!selAnc.closest('sup') || getComputedStyle(selAnc).verticalAlign === 'super';
        }
        btn.classList.toggle('active', active);
      }
    });

    // Heading select sync
    try {
      const block = (document.queryCommandValue('formatBlock') || '').toString().replace(/[<>]/g, '').toLowerCase();
      const headingSelect = $('#headingSelect');
      if (headingSelect) {
        headingSelect.value = ['h1', 'h2', 'h3', 'h4'].includes(block) ? block.toUpperCase() : 'p';
      }
    } catch (e) { }

    // Font Family sync (Accurately detect font family from clicked paragraph or DOM node)
    try {
      const sel = window.getSelection();
      const docxWs = document.getElementById('workspace');
      if (sel && sel.rangeCount && ((editor && editor.contains(sel.getRangeAt(0).commonAncestorContainer)) || (docxWs && docxWs.contains(sel.getRangeAt(0).commonAncestorContainer)))) {
        let node = sel.getRangeAt(0).startContainer;
        if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;
        if (node) {
          const fontElem = node.closest('[style*="font-family"], font[face]') || node;
          const compFont = (fontElem.tagName === 'FONT' ? fontElem.getAttribute('face') : null) || fontElem.style?.fontFamily || window.getComputedStyle(node).fontFamily;
          const cleanFont = compFont.replace(/['"]/g, '').split(',')[0].trim();
          const fontInput = $('#fontFamilyInput');
          if (fontInput && document.activeElement !== fontInput && cleanFont) {
            fontInput.value = cleanFont;
            fontInput.style.fontFamily = compFont;
          }
          const fontLabel = $('#fontFamilyLabel');
          if (fontLabel && cleanFont) {
            fontLabel.textContent = cleanFont;
            fontLabel.style.fontFamily = compFont;
          }
          $$('#fontFamilyPopover .spacing-opt-item').forEach(el => {
            el.classList.toggle('active', el.dataset.name?.toLowerCase() === cleanFont.toLowerCase());
          });
        }
      }
    } catch (e) { }

    // Font Size Number Input sync with computed style at cursor
    try {
      const fontSizeInput = $('#fontSizeInput');
      const sel = window.getSelection();
      if (fontSizeInput && sel && sel.rangeCount && isNodeInActiveDoc(sel.getRangeAt(0).commonAncestorContainer)) {
        if (document.activeElement !== fontSizeInput) {
          let node = sel.getRangeAt(0).startContainer;
          if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;
          if (node) {
            const compSize = window.getComputedStyle(node).fontSize;
            const pxVal = parseFloat(compSize);
            if (pxVal && !isNaN(pxVal)) {
              fontSizeInput.value = isDocxActive() ? Math.round(pxVal * 72 / 96) : Math.round(pxVal);
            }
          }
        }
      }
    } catch (e) { }
  }

  // Word and Character Counts (Accurate 0 chars when blank, strip phantom trailing newlines)
  function updateCounts() {
    if (document.body.classList.contains('docx-mode')) {
      if (window.DocEditor && window.DocEditor.updateCounts) {
        window.DocEditor.updateCounts();
      }
      return;
    }
    if (!editor) return;
    let rawText = editor.innerText || '';
    rawText = rawText.replace(/\r/g, '');
    if (rawText.endsWith('\n')) {
      rawText = rawText.slice(0, -1);
    }
    const cleanText = rawText.trim();
    const words = cleanText ? cleanText.split(/\s+/).filter(Boolean).length : 0;
    const chars = cleanText.length === 0 ? 0 : rawText.length;

    const wordCountEl = document.querySelector('#statusbar #wordCount') || $('#wordCount');
    const charCountEl = $('#charCount');

    if (wordCountEl) {
      wordCountEl.innerHTML = `<span class="word-num">${words}</span><span class="word-unit"> word${words !== 1 ? 's' : ''}</span>`;
    }
    if (charCountEl) charCountEl.textContent = `${chars} char${chars !== 1 ? 's' : ''}`;
  }

  // Accurate Line and Column Tracker across all document formats & tags
  function updateCursorPos() {
    const lineCountEl = $('#lineCount');
    if (!lineCountEl) return;

    if (document.body.classList.contains('docx-mode')) {
      if (window.DocEditor && window.DocEditor.updateCaret) {
        window.DocEditor.updateCaret();
      }
      return;
    }

    if (window.DocFlow.currentMode === 'view') {
      // In PDF viewer mode, show page indicator in status bar
      const pInfo = $('#pdfPageInfo')?.textContent || 'Page 1';
      lineCountEl.textContent = pInfo;
      return;
    }

    if (window.DocFlow.currentMode !== 'edit' || !editor) {
      lineCountEl.textContent = 'Ln 1, Col 1';
      return;
    }

    try {
      const sel = window.getSelection();
      if (!sel || !sel.rangeCount) {
        lineCountEl.textContent = 'Ln 1, Col 1';
        return;
      }
      const range = sel.getRangeAt(0);
      if (!editor.contains(range.commonAncestorContainer) && editor !== range.commonAncestorContainer) {
        lineCountEl.textContent = 'Ln 1, Col 1';
        return;
      }

      // Clone range up to cursor position
      const pre = range.cloneRange();
      pre.selectNodeContents(editor);
      pre.setEnd(range.startContainer, range.startOffset);

      // Clone contents into a temporary fragment to parse block boundaries
      const fragment = pre.cloneContents();
      const div = document.createElement('div');
      div.appendChild(fragment);

      // If document is empty or fragment has no text, ensure initial position is Ln 1, Col 1 (Issue 3)
      const editorText = (editor.textContent || '').replace(/\u200B/g, '');
      if (!editorText && (!div.textContent || div.textContent.replace(/\u200B/g, '').trim() === '')) {
        lineCountEl.textContent = 'Ln 1, Col 1';
        return;
      }

      // Remove bogus filler <br> in empty block elements so they don't count as false extra linebreaks
      div.querySelectorAll('p, div, li, h1, h2, h3, h4, h5, h6').forEach(block => {
        const brs = block.querySelectorAll('br');
        if (brs.length === 1 && (!block.textContent || block.textContent.trim() === '')) {
          brs[0].remove();
        }
      });

      // Convert remaining <br> to newline
      div.querySelectorAll('br').forEach(br => {
        br.replaceWith('\n');
      });

      // Insert linebreaks before block elements that start a new line
      const blockSelectors = 'p, div, h1, h2, h3, h4, h5, h6, li, tr, blockquote, pre, section, article';
      const blocks = div.querySelectorAll(blockSelectors);
      blocks.forEach(el => {
        if (el.previousElementSibling) {
          el.insertAdjacentText('beforebegin', '\n');
        } else if (el.previousSibling && el.previousSibling.textContent && el.previousSibling.textContent.trim()) {
          el.insertAdjacentText('beforebegin', '\n');
        }
      });

      const text = div.textContent || '';
      const lines = text.split('\n');
      const ln = Math.max(1, lines.length);
      const lastLine = lines[lines.length - 1];
      const col = Math.max(1, (lastLine ? lastLine.length : 0) + 1);

      lineCountEl.textContent = `Ln ${ln}, Col ${col}`;
    } catch (e) {
      lineCountEl.textContent = 'Ln 1, Col 1';
    }
  }

  // Color Pickers Wiring
  function setupColorPickers() {
    const textBtn = $('#textColorBtn');
    const textInput = $('#textColorInput');
    const textBar = $('#textColorBar');

    const bgBtn = $('#bgColorBtn');
    const bgInput = $('#bgColorInput');
    const bgBar = $('#bgColorBar');

    const applyColorToActiveDoc = (mode, hexColor) => {
      if (window.DocFlow.currentMode !== 'edit') {
        showToast(mode === 'fore' ? 'Open a document in edit mode to change text color' : 'Open a document in edit mode to highlight text', 'info');
        return;
      }
      const excelCells = getSelectedExcelCells();
      if (excelCells.length > 0) {
        saveSnapshot();
        const sel = window.getSelection();
        const hasTextSel = sel && !sel.isCollapsed && excelCells.some(c => c.contains(sel.anchorNode));
        if (mode === 'fore') {
          if (hasTextSel) {
            restoreSelection();
            document.execCommand('styleWithCSS', false, true);
            document.execCommand('foreColor', false, hexColor);
          } else {
            excelCells.forEach(c => {
              c.style.setProperty('color', hexColor, 'important');
              c.querySelectorAll('*').forEach(child => child.style.setProperty('color', hexColor, 'important'));
            });
          }
          notifyChange();
          saveSnapshot();
          showToast('Cell text color applied', 'success');
        } else {
          if (hasTextSel) {
            restoreSelection();
            try {
              document.execCommand('styleWithCSS', false, true);
              document.execCommand('hiliteColor', false, hexColor);
            } catch (e) {
              document.execCommand('backColor', false, hexColor);
            }
          } else {
            excelCells.forEach(c => {
              const text = c.innerHTML;
              if (text && text.trim()) {
                c.innerHTML = `<span class="excel-text-highlight" style="background-color: ${hexColor}; padding: 1px 3px; border-radius: 2px;">${text}</span>`;
              }
            });
          }
          notifyChange();
          saveSnapshot();
          showToast('Text highlight applied', 'success');
        }
        return;
      }

      restoreSelection();
      focusEditor();
      restoreSelection();
      execCmd(mode === 'fore' ? 'foreColor' : 'hiliteColor', hexColor);
      showToast(mode === 'fore' ? 'Text color applied' : 'Text highlight color applied', 'success');
    };

    if (textBtn && textInput) {
      const saveSelForPicker = () => saveSelection();
      textBtn.addEventListener('pointerdown', saveSelForPicker, true);
      textBtn.addEventListener('mousedown', saveSelForPicker, true);
      textInput.addEventListener('pointerdown', saveSelForPicker, true);
      textInput.addEventListener('mousedown', saveSelForPicker, true);

      textBtn.addEventListener('click', (e) => {
        if (e.target !== textInput) {
          saveSelection();
          if (typeof textInput.showPicker === 'function') textInput.showPicker();
          else textInput.click();
        }
      });

      textInput.addEventListener('input', function () {
        if (textBar) textBar.style.background = this.value;
      });

      textInput.addEventListener('change', function () {
        if (textBar) textBar.style.background = this.value;
        applyColorToActiveDoc('fore', this.value);
      });
    }

    if (bgBtn && bgInput) {
      const saveSelForBg = () => saveSelection();
      bgBtn.addEventListener('pointerdown', saveSelForBg, true);
      bgBtn.addEventListener('mousedown', saveSelForBg, true);
      bgInput.addEventListener('pointerdown', saveSelForBg, true);
      bgInput.addEventListener('mousedown', saveSelForBg, true);

      bgBtn.addEventListener('click', (e) => {
        if (e.target !== bgInput) {
          saveSelection();
          if (typeof bgInput.showPicker === 'function') bgInput.showPicker();
          else bgInput.click();
        }
      });

      bgInput.addEventListener('input', function () {
        if (bgBar) bgBar.style.background = this.value;
      });

      bgInput.addEventListener('change', function () {
        if (bgBar) bgBar.style.background = this.value;
        applyColorToActiveDoc('hilite', this.value);
      });
    }
  }

  // Insert Table
  function setupTableInsert() {
    const btn = $('#insertTableBtn') || $('#ribbonInsertTableBtn');
    const insertBtn = $('#tableInsert');

    if (btn) {
      btn.addEventListener('click', () => {
        if (window.DocFlow.currentMode !== 'edit') {
          showToast('Open a document in edit mode first', 'info');
          return;
        }
        saveSelection();
        $('#tableRows').value = '3';
        $('#tableCols').value = '3';
        openModal('#tableModal');
      });
    }

    const linesBtn = $('#ribbonTableLinesBtn');
    if (linesBtn) {
      linesBtn.addEventListener('click', () => {
        if (window.DocFlow.currentMode !== 'edit') {
          showToast('Open a document in edit mode first', 'info');
          return;
        }
        saveSelection();
        openModal('#tableModal');
      });
    }

    const bColorInput = $('#tableBorderColor');
    const bColorLabel = $('#tableBorderColorLabel');
    if (bColorInput && bColorLabel) {
      bColorInput.addEventListener('input', e => {
        bColorLabel.textContent = e.target.value;
      });
    }

    if (insertBtn) {
      insertBtn.addEventListener('click', () => {
        const rows = Math.min(25, Math.max(1, parseInt($('#tableRows').value) || 3));
        const cols = Math.min(12, Math.max(1, parseInt($('#tableCols').value) || 3));
        const includeRowHeader = $('#tableRowHeaderCheck')?.checked === true;
        const includeColHeader = $('#tableColHeaderCheck')?.checked === true;
        const borderRule = '1px solid var(--border, #cbd5e1)';
        const tableWidth = '100%';
        const marginStyle = 'margin: 14px 0;';
        const collapseStyle = 'border-collapse: collapse;';
        const cellPadding = '8px 12px';

        closeModal('#tableModal');

        saveSnapshot();

        let tableHtml = `<table class="doc-table" style="width:${tableWidth}; ${marginStyle} ${collapseStyle} border:${borderRule};">`;
        if (includeRowHeader) {
          tableHtml += '<thead><tr>';
          if (includeColHeader) {
            tableHtml += `<th style="min-width:60px;padding:${cellPadding};background:var(--bg-tertiary);border:${borderRule};font-weight:700;"><br></th>`;
          }
          for (let c = 1; c <= cols; c++) {
            tableHtml += `<th style="min-width:60px;padding:${cellPadding};background:var(--bg-tertiary);border:${borderRule};font-weight:700;"><br></th>`;
          }
          tableHtml += '</tr></thead>';
        }
        tableHtml += '<tbody>';
        for (let r = 1; r <= rows; r++) {
          tableHtml += '<tr>';
          if (includeColHeader) {
            tableHtml += `<th style="min-width:60px;padding:${cellPadding};background:var(--bg-tertiary);border:${borderRule};font-weight:700;"><br></th>`;
          }
          for (let c = 1; c <= cols; c++) {
            tableHtml += `<td style="min-width:60px;padding:${cellPadding};border:${borderRule};"><br></td>`;
          }
          tableHtml += '</tr>';
        }
        tableHtml += '</tbody></table><p><br></p>';

        const excelContainer = document.querySelector('.excel-spreadsheet-container');
        if (excelContainer) {
          const table = excelContainer.querySelector('.excel-grid-table');
          if (table) {
            saveSnapshot();
            const activeCell = window._activeExcelCell || table.querySelector('td.excel-cell-selected') || table.querySelector('tbody tr td');
            let startRow = activeCell ? activeCell.closest('tr').rowIndex : 1;
            let startCol = activeCell ? activeCell.cellIndex : 1;

            const totalRows = rows + (includeRowHeader ? 1 : 0);
            const totalCols = cols + (includeColHeader ? 1 : 0);

            const tbody = table.querySelector('tbody');
            const thead = table.querySelector('thead tr');

            // Ensure grid has enough columns
            const currentCols = thead ? thead.children.length - 1 : 1;
            const neededCols = startCol + totalCols - 1;
            if (neededCols > currentCols) {
              for (let c = currentCols + 1; c <= neededCols; c++) {
                const colLetter = String.fromCharCode(64 + c);
                const th = document.createElement('th');
                th.className = 'excel-col-hdr';
                th.textContent = colLetter;
                thead?.appendChild(th);
                table.querySelectorAll('tbody tr').forEach(tr => {
                  const td = document.createElement('td');
                  td.contentEditable = 'true';
                  td.dataset.coord = `${colLetter}${tr.rowIndex}`;
                  tr.appendChild(td);
                });
              }
            }

            // Ensure grid has enough rows
            const currentRows = tbody ? tbody.rows.length : 0;
            const neededRows = startRow + totalRows - 1;
            if (tbody && neededRows > currentRows) {
              const totalColsNow = thead ? thead.children.length - 1 : totalCols;
              for (let r = currentRows + 1; r <= neededRows; r++) {
                const tr = document.createElement('tr');
                const rowTh = document.createElement('th');
                rowTh.className = 'excel-row-hdr';
                rowTh.textContent = r;
                tr.appendChild(rowTh);
                for (let c = 1; c <= totalColsNow; c++) {
                  const td = document.createElement('td');
                  td.contentEditable = 'true';
                  td.dataset.coord = `${String.fromCharCode(64 + c)}${r}`;
                  tr.appendChild(td);
                }
                tbody.appendChild(tr);
              }
            }

            // Clear previous cell selection
            table.querySelectorAll('td.excel-cell-selected').forEach(c => c.classList.remove('excel-cell-selected'));

            // Populate table cells with styles without pre-filled names
            for (let r = 0; r < totalRows; r++) {
              const rowElem = table.rows[startRow + r];
              if (!rowElem) continue;
              for (let c = 0; c < totalCols; c++) {
                const cellElem = rowElem.children[startCol + c];
                if (!cellElem || cellElem.tagName !== 'TD') continue;
                cellElem.classList.add('excel-cell-selected');

                const isHeaderCell = (includeRowHeader && r === 0) || (includeColHeader && c === 0);
                if (isHeaderCell) {
                  cellElem.style.fontWeight = 'bold';
                  cellElem.style.backgroundColor = 'rgba(22, 163, 74, 0.22)';
                  cellElem.style.color = 'var(--text-primary)';
                  cellElem.style.textAlign = 'center';
                  cellElem.style.border = '1.5px solid #16a34a';
                } else {
                  cellElem.style.border = '1px solid #16a34a';
                  cellElem.style.fontWeight = 'normal';
                }
              }
            }

            const firstFormattedCell = table.rows[startRow]?.children[startCol];
            if (firstFormattedCell && firstFormattedCell.tagName === 'TD') {
              window._activeExcelCell = firstFormattedCell;
              firstFormattedCell.focus();
            }

            window.DocFlow.setupExcelInteractions?.();
            window.DocFlow.Editor?.notifyChange();
            window.DocFlow.Editor?.saveSnapshot?.(true);
            window.DocFlow.Editor?.updateToolbarState?.();
            const hdrText = (includeRowHeader && includeColHeader) ? 'with row & column headers' : (includeRowHeader ? 'with row header' : (includeColHeader ? 'with column header' : 'table'));
            showToast(`Inserted ${rows}×${cols} ${hdrText} into spreadsheet grid`, 'success');
            return;
          }
        }

        if (window.DocFlow?.isPptxDocument?.()) {
          const curSlide = (window.DocFlow?.getCurrentSlideWrapper?.() || document.querySelector('.pptx-slide-wrapper.active-slide') || document.querySelector('.pptx-slide-card'));
          const card = curSlide ? (curSlide.classList.contains('pptx-slide-card') ? curSlide : curSlide.querySelector('.pptx-slide-card')) : null;
          if (card) {
            saveSnapshot(true);
            const pptTableW = Math.min(440, Math.max(200, (card.clientWidth || 720) - 64));
            const temp = document.createElement('div');
            temp.innerHTML = tableHtml;
            const tbl = temp.querySelector('table');
            if (tbl) {
              tbl.style.width = pptTableW + 'px';
              tbl.style.margin = '0';
              if (window.DocFlow?.placePptSlideElement) {
                window.DocFlow.placePptSlideElement(card, tbl, { defaultW: pptTableW, defaultH: Math.max(90, rows * 36) });
              } else {
                card.appendChild(tbl);
              }
            }
            window.DocFlow.Editor?.notifyChange();
            window.DocFlow.Editor?.saveSnapshot?.(true);
            const hdrText = (includeRowHeader && includeColHeader) ? 'with row & column headers' : (includeRowHeader ? 'with row header' : (includeColHeader ? 'with column header' : 'table'));
            showToast(`Inserted ${rows}×${cols} ${hdrText} onto slide (drag handle to arrange)`, 'success');
            return;
          }
        }

        insertHtmlAtCursor(tableHtml);
        const hdrText = (includeRowHeader && includeColHeader) ? 'with row & column headers' : (includeRowHeader ? 'with row header' : (includeColHeader ? 'with column header' : 'table'));
        showToast(`Inserted ${rows}×${cols} ${hdrText}`, 'success');
      });
    }
  }

  // Table Row & Column Resizing (Requirement 3)
  let removeTableCleanly = () => false;
  let tryRemoveTableOnKey = () => false;
  function setupTableResizing() {
    let resizingCol = null;
    let resizingRow = null;
    let isCornerResizing = false;
    let isTableMoving = false;
    let startX = 0;
    let startY = 0;
    let startWidth = 0;
    let startHeight = 0;
    let startTableWidth = 0;
    let startTableHeight = 0;
    let startRowHeights = [];
    let startColWidths = [];
    let excelScrollCooldown = 0;
    let targetRow = null;
    let colIndex = -1;
    let activeTable = null;
    let tableGhostIndicator = null;
    let resizeLockScrollTop = null;
    let resizeLockScrollLeft = null;

    const lockScrollDuringResize = () => {
      const wrap = $('#editorWrap');
      if (wrap) {
        resizeLockScrollTop = wrap.scrollTop;
        resizeLockScrollLeft = wrap.scrollLeft;
      }
    };

    const unlockScrollAfterResize = () => {
      resizeLockScrollTop = null;
      resizeLockScrollLeft = null;
      document.body.style.userSelect = '';
      document.body.style.webkitUserSelect = '';
    };

    const isTableFocusedOrActive = (tbl) => {
      if (!tbl) return false;
      if (tbl.classList.contains('df-table-selected')) return true;
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0) {
        const range = sel.getRangeAt(0);
        if (range && (tbl.contains(range.commonAncestorContainer) || tbl === range.commonAncestorContainer || tbl.contains(sel.anchorNode) || tbl.contains(sel.focusNode))) {
          return true;
        }
      }
      return false;
    };

    // Floating move handle for table
    const tableMoveHandle = document.createElement('div');
    tableMoveHandle.className = 'df-table-move-handle';
    tableMoveHandle.title = 'Click and drag to move table';
    tableMoveHandle.innerHTML = '<i class="fas fa-arrows-up-down-left-right" style="font-size:12px;"></i>';
    tableMoveHandle.style.cssText = 'position:fixed;width:24px;height:24px;background:var(--accent,#0284c7);color:#ffffff;border-radius:4px;display:none;align-items:center;justify-content:center;cursor:move;z-index:999;box-shadow:0 2px 8px rgba(0,0,0,0.25);user-select:none;pointer-events:auto;';
    document.body.appendChild(tableMoveHandle);

    // Floating delete button for entire table (Issue 2)
    const tableDeleteHandle = document.createElement('div');
    tableDeleteHandle.className = 'df-table-delete-btn';
    tableDeleteHandle.title = 'Delete Table';
    tableDeleteHandle.innerHTML = '<i class="fas fa-trash-can" style="font-size:11px;"></i>';
    tableDeleteHandle.style.cssText = 'position:fixed;width:24px;height:24px;background:#ef4444;color:#ffffff;border-radius:4px;display:none;align-items:center;justify-content:center;cursor:pointer;z-index:999;box-shadow:0 2px 8px rgba(0,0,0,0.25);user-select:none;pointer-events:auto;';
    document.body.appendChild(tableDeleteHandle);

    // Floating corner resize handle for entire table
    const tableCornerHandle = document.createElement('div');
    tableCornerHandle.className = 'df-table-corner-handle';
    tableCornerHandle.title = 'Click and drag to resize entire table';
    tableCornerHandle.style.cssText = 'position:fixed;width:14px;height:14px;background:#ffffff;border:2px solid var(--accent,#0284c7);border-radius:2px;display:none;cursor:nwse-resize;z-index:999;box-shadow:0 1px 4px rgba(0,0,0,0.25);box-sizing:border-box;user-select:none;touch-action:none;';
    document.body.appendChild(tableCornerHandle);

    // Floating visual resizer line guide for columns and rows (Issue 3.b & Issue 1.b)
    const tableResizeGuide = document.createElement('div');
    tableResizeGuide.id = 'dfTableResizeGuide';
    tableResizeGuide.style.cssText = 'position:fixed;display:none;z-index:1000;pointer-events:none;background:#0284c7;box-shadow:0 0 10px rgba(2,132,199,0.9), 0 0 4px #0284c7;transition:none;border-radius:2px;';
    document.body.appendChild(tableResizeGuide);

    const showResizeGuide = (tbl, isCol, clientX, clientY, rectOrTRect) => {
      if (!tableResizeGuide) return;
      const isExcel = tbl?.classList?.contains('excel-grid-table') || tbl?.closest?.('.excel-spreadsheet-container') || document.body.dataset.mode === 'excel';
      const isTouch = window.matchMedia('(pointer: coarse)').matches || ('ontouchstart' in window);
      if (isExcel && isTouch) {
        tableResizeGuide.classList.add('excel-mode');
        tableResizeGuide.style.background = 'none';
        tableResizeGuide.style.boxShadow = 'none';
        tableResizeGuide.style.border = 'none';
        tableResizeGuide.style.display = 'flex';
        tableResizeGuide.style.alignItems = 'center';
        tableResizeGuide.style.justifyContent = 'center';
        tableResizeGuide.style.width = '24px';
        tableResizeGuide.style.height = '24px';
        tableResizeGuide.style.left = (clientX - 12) + 'px';
        tableResizeGuide.style.top = (clientY - 12) + 'px';
        const arrow = isCol ? '⬌' : '⬍';
        tableResizeGuide.innerHTML = `<span class="df-excel-resizer-arrow" style="color:#16a34a;font-size:20px;font-weight:900;line-height:1;user-select:none;pointer-events:none;filter:drop-shadow(0 0 2px rgba(22,163,74,0.7));">${arrow}</span>`;
      } else {
        tableResizeGuide.classList.remove('excel-mode');
        tableResizeGuide.innerHTML = '';
        tableResizeGuide.style.background = isExcel ? '#16a34a' : '#0284c7';
        tableResizeGuide.style.boxShadow = isExcel ? '0 0 8px rgba(22,163,74,0.8)' : '0 0 10px rgba(2,132,199,0.9), 0 0 4px #0284c7';
        tableResizeGuide.style.border = 'none';
        tableResizeGuide.style.display = 'block';
        const isMobileGuide = window.innerWidth <= 768 || window.matchMedia('(pointer: coarse)').matches;
        const guideThickness = isMobileGuide ? 5 : 2;
        const guideOffset = isMobileGuide ? 2 : 1;
        if (isCol) {
          tableResizeGuide.style.width = guideThickness + 'px';
          tableResizeGuide.style.height = (rectOrTRect?.height || 20) + 'px';
          tableResizeGuide.style.top = (rectOrTRect?.top || 0) + 'px';
          tableResizeGuide.style.left = Math.round(clientX - guideOffset) + 'px';
        } else {
          tableResizeGuide.style.height = guideThickness + 'px';
          tableResizeGuide.style.width = (rectOrTRect?.width || 20) + 'px';
          tableResizeGuide.style.left = (rectOrTRect?.left || 0) + 'px';
          tableResizeGuide.style.top = Math.round(clientY - guideOffset) + 'px';
        }
      }
    };

    const hideResizeGuide = () => {
      if (!tableResizeGuide) return;
      tableResizeGuide.style.display = 'none';
      tableResizeGuide.innerHTML = '';
      tableResizeGuide.classList.remove('excel-mode');
    };

    const hideTableHandles = () => {
      if (tableDeleteHandle) tableDeleteHandle.style.display = 'none';
      if (tableMoveHandle) tableMoveHandle.style.display = 'none';
      if (tableCornerHandle) tableCornerHandle.style.display = 'none';
      hideResizeGuide();
    };

    const positionTableHandles = (tbl) => {
      if (!tbl || !document.body.contains(tbl) || tbl.classList.contains('excel-grid-table') || tbl.closest('.excel-spreadsheet-container') || document.body.dataset.mode === 'excel') {
        hideTableHandles();
        return;
      }
      const wrap = $('#editorWrap');
      const wrapRect = wrap ? wrap.getBoundingClientRect() : { top: 0, bottom: window.innerHeight, left: 0, right: window.innerWidth };
      const r = tbl.getBoundingClientRect();
      if ((r.width === 0 && r.height === 0) || r.bottom < wrapRect.top || r.top > wrapRect.bottom || r.right < wrapRect.left || r.left > wrapRect.right) {
        hideTableHandles();
        return;
      }

      const handleTop = r.top - 4;
      const delHandleTop = r.top + 24;
      if (delHandleTop < wrapRect.top || handleTop > wrapRect.bottom) {
        tableMoveHandle.style.display = 'none';
        tableDeleteHandle.style.display = 'none';
      } else {
        tableMoveHandle.style.display = 'flex';
        tableMoveHandle.style.left = Math.max(4, Math.round(r.left - 28)) + 'px';
        tableMoveHandle.style.top = Math.round(handleTop) + 'px';

        tableDeleteHandle.style.display = 'flex';
        tableDeleteHandle.style.left = Math.max(4, Math.round(r.left - 28)) + 'px';
        tableDeleteHandle.style.top = Math.round(delHandleTop) + 'px';
      }

      const cornerTop = r.bottom - 6;
      const cornerLeft = r.right - 6;
      if (cornerTop < wrapRect.top || cornerTop > wrapRect.bottom || cornerLeft < wrapRect.left || cornerLeft > wrapRect.right) {
        tableCornerHandle.style.display = 'none';
      } else {
        tableCornerHandle.style.display = 'block';
        tableCornerHandle.style.left = Math.round(cornerLeft) + 'px';
        tableCornerHandle.style.top = Math.round(cornerTop) + 'px';
      }
    };

    // Corner handle mousedown & touchstart
    const onCornerStart = (clientX, clientY) => {
      if (!activeTable) return;
      isCornerResizing = true;
      isTableMoving = false;
      lockScrollDuringResize();
      startX = clientX;
      startY = clientY;
      startTableWidth = activeTable.offsetWidth;
      startTableHeight = activeTable.offsetHeight;
      startRowHeights = Array.from(activeTable.rows).map(r => r.offsetHeight);
      const firstRow = activeTable.rows[0];
      startColWidths = firstRow ? Array.from(firstRow.cells).map(c => c.offsetWidth) : [];
      saveSnapshot(true);
      document.body.style.cursor = 'nwse-resize';
      document.body.style.userSelect = 'none';
      document.body.style.webkitUserSelect = 'none';
    };

    tableCornerHandle.addEventListener('mousedown', e => {
      if (!activeTable) return;
      e.preventDefault();
      e.stopPropagation();
      onCornerStart(e.clientX, e.clientY);
    });

    tableCornerHandle.addEventListener('touchstart', e => {
      if (!activeTable || !e.touches || !e.touches[0]) return;
      e.preventDefault();
      e.stopPropagation();
      onCornerStart(e.touches[0].clientX, e.touches[0].clientY);
    }, { passive: false });

    let startTableDragX = 0, startTableDragY = 0, startTableLeft = 0, startTableTop = 0, movingPptSlideCard = null;

    // Move handle mousedown & touchstart
    const onMoveStart = (clientX, clientY) => {
      if (!activeTable) return;
      isTableMoving = true;
      lockScrollDuringResize();
      tableMoveHandle.style.pointerEvents = 'none';
      movingPptSlideCard = activeTable.closest('.pptx-slide-card');
      if (movingPptSlideCard) {
        const cRect = movingPptSlideCard.getBoundingClientRect();
        const tRect = activeTable.getBoundingClientRect();
        if (getComputedStyle(activeTable).position !== 'absolute') {
          activeTable.style.width = Math.min(Math.round(tRect.width), Math.max(160, movingPptSlideCard.clientWidth - 28)) + 'px';
          activeTable.style.position = 'absolute';
          activeTable.style.left = Math.round(tRect.left - cRect.left) + 'px';
          activeTable.style.top = Math.round(tRect.top - cRect.top) + 'px';
          activeTable.style.margin = '0';
        }
        startTableDragX = clientX || tRect.left;
        startTableDragY = clientY || tRect.top;
        startTableLeft = parseFloat(activeTable.style.left) || 0;
        startTableTop = parseFloat(activeTable.style.top) || 0;
      }
      saveSnapshot(true);
      document.body.style.cursor = 'move';
      document.body.style.userSelect = 'none';
      document.body.style.webkitUserSelect = 'none';
    };

    // Select and remove tables cleanly (Issue 2)
    const selectTable = (tbl) => {
      if (!tbl || tbl.classList.contains('excel-grid-table') || tbl.closest('.excel-spreadsheet-container')) return;
      window._activeDocTable = tbl;
      const targetRoot = getActiveDocContainer() || editor;
      targetRoot.querySelectorAll('table.df-table-selected').forEach(t => {
        if (t !== tbl) t.classList.remove('df-table-selected');
      });
      tbl.classList.add('df-table-selected');
      try {
        const sel = window.getSelection();
        if (sel) {
          const range = document.createRange();
          range.selectNode(tbl);
          sel.removeAllRanges();
          sel.addRange(range);
          savedSelection = range.cloneRange();
        }
      } catch (_) {}
    };

    removeTableCleanly = (tbl) => {
      if (!tbl || !tbl.parentNode) return false;
      if (tbl.classList.contains('excel-grid-table') || tbl.closest('.excel-spreadsheet-container')) return false;

      saveSnapshot(true);
      const parent = tbl.parentNode;
      let targetNode = null;
      let placeAtStart = false;

      if (tbl.previousElementSibling && !tbl.previousElementSibling.classList.contains('doc-header-area') && !tbl.previousElementSibling.classList.contains('df-page-header')) {
        targetNode = tbl.previousElementSibling;
        placeAtStart = false;
      } else if (tbl.nextElementSibling && !tbl.nextElementSibling.classList.contains('doc-footer-area') && !tbl.nextElementSibling.classList.contains('df-page-footer')) {
        targetNode = tbl.nextElementSibling;
        placeAtStart = true;
      } else {
        const p = document.createElement('p');
        p.innerHTML = '<br>';
        parent.insertBefore(p, tbl);
        targetNode = p;
        placeAtStart = true;
      }

      tbl.classList.remove('df-table-selected');
      if (activeTable === tbl) activeTable = null;
      if (tableMoveHandle) tableMoveHandle.style.display = 'none';
      if (tableDeleteHandle) tableDeleteHandle.style.display = 'none';
      if (tableCornerHandle) tableCornerHandle.style.display = 'none';
      hideResizeGuide();

      tbl.remove();

      try {
        const sel = window.getSelection();
        if (sel && targetNode) {
          const range = document.createRange();
          range.selectNodeContents(targetNode);
          range.collapse(placeAtStart);
          sel.removeAllRanges();
          if (!isMobileView()) {
            sel.addRange(range);
            savedSelection = range.cloneRange();
          }
        }
      } catch (_) {}

      saveSnapshot(true);
      notifyChange();
      showToast('Table removed', 'info');
      return true;
    };

    const onDeleteTableClick = (e) => {
      if (!activeTable) return;
      e.preventDefault();
      e.stopPropagation();
      removeTableCleanly(activeTable);
    };
    tableDeleteHandle.addEventListener('click', onDeleteTableClick);
    tableDeleteHandle.addEventListener('touchstart', onDeleteTableClick, { passive: false });

    // Table Removal Logic for Backspace & Delete (Issue 2)
    tryRemoveTableOnKey = (isDeleteKey = false) => {
      // 1. If a table is explicitly selected (.df-table-selected)
      const selectedTable = (getActiveDocContainer() || editor).querySelector('table.df-table-selected');
      if (selectedTable && !selectedTable.classList.contains('excel-grid-table') && !selectedTable.closest('.excel-spreadsheet-container')) {
        removeTableCleanly(selectedTable);
        return true;
      }

      const sel = window.getSelection();
      if (!sel || !sel.rangeCount) return false;
      const range = sel.getRangeAt(0);
      let node = range.commonAncestorContainer;
      if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;

      // 2. If cursor/selection is inside a document table (Issue 2)
      const curTable = node.closest ? node.closest('table:not(.excel-grid-table)') : null;
      if (curTable && isNodeInActiveDoc(curTable) && !curTable.closest('.excel-spreadsheet-container')) {
        const tblText = (curTable.innerText || curTable.textContent || '').trim();
        const isEmptyTable = tblText.length === 0;

        // If the table only has 1 row left (Issue 2: ensure complete removal with no last row left behind)
        if (curTable.rows.length <= 1) {
          removeTableCleanly(curTable);
          return true;
        }

        const allRows = Array.from(curTable.rows);
        const spansFirstToLast = allRows.length > 0 && range.intersectsNode(allRows[0]) && range.intersectsNode(allRows[allRows.length - 1]);

        const selText = sel.toString().trim();
        const isFullTableSelected = !range.collapsed && (
          (selText && selText === tblText) ||
          spansFirstToLast ||
          (range.startContainer === curTable && range.endContainer === curTable) ||
          (range.commonAncestorContainer === curTable) ||
          (range.commonAncestorContainer === curTable.querySelector('tbody')) ||
          (curTable.contains(range.startContainer) && curTable.contains(range.endContainer) && range.cloneContents().querySelectorAll('tr').length === curTable.rows.length)
        );

        if (isFullTableSelected || isEmptyTable) {
          removeTableCleanly(curTable);
          return true;
        }
      }

      // 3. If selection spans across a table from outside (Issue 2)
      if (!range.collapsed) {
        const tables = Array.from(editor.querySelectorAll('table:not(.excel-grid-table)'));
        for (const t of tables) {
          if (!t.closest('.excel-spreadsheet-container') && range.intersectsNode(t)) {
            try {
              const startsBefore = range.comparePoint(t, 0) >= 0;
              const endsAfter = range.comparePoint(t, t.childNodes.length) <= 0;
              if (startsBefore && endsAfter) {
                removeTableCleanly(t);
                return true;
              }
            } catch (_) {}
          }
        }
      }

      // 4. If collapsed cursor is in an empty paragraph right after a table and user presses Backspace
      if (range.collapsed && !isDeleteKey) {
        const block = node.closest('p, div, h1, h2, h3, h4, blockquote');
        if (block && (block.innerText || block.textContent || '').trim().length === 0 && block.previousElementSibling?.tagName === 'TABLE') {
          const prevTable = block.previousElementSibling;
          if (!prevTable.classList.contains('excel-grid-table') && !prevTable.closest('.excel-spreadsheet-container')) {
            removeTableCleanly(prevTable);
            return true;
          }
        }
      }

      // 5. If collapsed cursor is right before a table and user presses Delete
      if (range.collapsed && isDeleteKey) {
        const block = node.closest('p, div, h1, h2, h3, h4, blockquote');
        if (block && (block.innerText || block.textContent || '').trim().length === 0 && block.nextElementSibling?.tagName === 'TABLE') {
          const nextTable = block.nextElementSibling;
          if (!nextTable.classList.contains('excel-grid-table') && !nextTable.closest('.excel-spreadsheet-container')) {
            removeTableCleanly(nextTable);
            return true;
          }
        }
      }

      return false;
    };

    tableMoveHandle.addEventListener('mousedown', e => {
      if (!activeTable) return;
      e.preventDefault();
      e.stopPropagation();
      selectTable(activeTable);
      onMoveStart(e.clientX, e.clientY);
    });

    tableMoveHandle.addEventListener('touchstart', e => {
      if (!activeTable || !e.touches || !e.touches[0]) return;
      e.preventDefault();
      e.stopPropagation();
      selectTable(activeTable);
      onMoveStart(e.touches[0].clientX, e.touches[0].clientY);
    }, { passive: false });

    tableMoveHandle.addEventListener('click', e => {
      if (!activeTable) return;
      e.preventDefault();
      e.stopPropagation();
      selectTable(activeTable);
    });

    const onOutsideTableClick = (e) => {
      const clickedTable = e.target.closest?.('table:not(.excel-grid-table)');
      const isInsideHandle = e.target.closest?.('.df-table-move-handle, .df-table-corner-handle, .df-table-delete-btn');
      if (clickedTable && !clickedTable.closest('.excel-spreadsheet-container')) {
        activeTable = clickedTable;
        window._activeDocTable = clickedTable;
        positionTableHandles(clickedTable);
        return;
      }
      if (!isInsideHandle) {
        hideTableHandles();
        activeTable = null;
        window._activeDocTable = null;
        document.querySelectorAll('table.df-table-selected').forEach(t => t.classList.remove('df-table-selected'));
      }
    };
    document.addEventListener('click', onOutsideTableClick);
    document.addEventListener('pointerdown', onOutsideTableClick);
    window.addEventListener('blur', hideTableHandles);

    // Update positions on editor scroll and suppress resizer during scroll (Issue 1 & Issue 3.c)
    let isSpreadsheetScrolling = false;
    let spreadsheetScrollTimer = null;

    const onExcelScroll = () => {
      const wrap = isDocxActive() ? getDocxWorkspace() : $('#editorWrap');
      // Never interrupt or reset while user is actively resizing or moving table
      if (isCornerResizing || isTableMoving || resizingCol || resizingRow) {
        if (wrap && resizeLockScrollTop !== null) {
          wrap.scrollTop = resizeLockScrollTop;
          wrap.scrollLeft = resizeLockScrollLeft;
        }
        return;
      }

      excelScrollCooldown = Date.now() + 800;
      isSpreadsheetScrolling = true;
      document.body.style.cursor = '';
      hideResizeGuide();
      document.body.classList.remove('is-table-resizing-col', 'is-table-resizing-row', 'is-excel-resizing');

      clearTimeout(spreadsheetScrollTimer);
      spreadsheetScrollTimer = setTimeout(() => {
        isSpreadsheetScrolling = false;
      }, 500);

      if (activeTable) {
        const wrapRect = wrap ? wrap.getBoundingClientRect() : { top: 0, bottom: window.innerHeight, left: 0, right: window.innerWidth };
        const r = activeTable.getBoundingClientRect();
        if (r.bottom < wrapRect.top || r.top > wrapRect.bottom || r.right < wrapRect.left || r.left > wrapRect.right) {
          hideTableHandles();
        } else {
          positionTableHandles(activeTable);
        }
      }
    };

    // Use capture phase to catch scroll events on any element including .excel-sheet-viewport
    document.addEventListener('scroll', onExcelScroll, { capture: true, passive: true });
    document.addEventListener('wheel', onExcelScroll, { capture: true, passive: true });
    window.addEventListener('scroll', onExcelScroll, { capture: true, passive: true });
    window.addEventListener('wheel', onExcelScroll, { capture: true, passive: true });
    $('#editorWrap')?.addEventListener('scroll', onExcelScroll, { capture: true, passive: true });
    getDocxWorkspace()?.addEventListener('scroll', onExcelScroll, { capture: true, passive: true });
    document.querySelector('.excel-spreadsheet-container')?.addEventListener('scroll', onExcelScroll, { capture: true, passive: true });
    document.querySelector('.excel-sheet-viewport')?.addEventListener('scroll', onExcelScroll, { capture: true, passive: true });

    const handleTableMove = (clientX, clientY) => {
      const wrap = isDocxActive() ? getDocxWorkspace() : $('#editorWrap');
      if (wrap && resizeLockScrollTop !== null && (isCornerResizing || isTableMoving || resizingCol || resizingRow)) {
        wrap.scrollTop = resizeLockScrollTop;
        wrap.scrollLeft = resizeLockScrollLeft;
      }

      if (isCornerResizing && activeTable) {
        const dx = clientX - startX;
        const dy = clientY - startY;

        // Ignore micro-touch vibrations (< 3px) so clicking/tapping the corner handle doesn't shift the table
        if (Math.abs(dx) < 3 && Math.abs(dy) < 3) {
          return true;
        }

        const newWidth = Math.max(100, Math.round(startTableWidth + dx));
        activeTable.style.setProperty('width', newWidth + 'px', 'important');
        activeTable.style.maxWidth = 'none';
        if (!activeTable.dataset.wrap || activeTable.dataset.wrap === 'inline') {
          activeTable.dataset.wrap = 'inline';
          activeTable.style.setProperty('display', 'inline-table', 'important');
          activeTable.style.verticalAlign = 'top';
        }

        // Proportional column resizing based on fixed startColWidths
        if (startTableWidth > 0 && startColWidths.length > 0) {
          const colRatio = newWidth / startTableWidth;
          Array.from(activeTable.rows).forEach(r => {
            Array.from(r.cells).forEach((c, idx) => {
              if (startColWidths[idx] !== undefined) {
                const cw = Math.max(20, Math.round(startColWidths[idx] * colRatio));
                c.style.width = cw + 'px';
                c.style.minWidth = cw + 'px';
              }
            });
          });
        }

        // Proportional row resizing based on fixed startRowHeights (avoids compounding runaway explosion)
        const newHeight = Math.max(40, Math.round(startTableHeight + dy));
        if (startTableHeight > 0 && startRowHeights.length > 0) {
          const rowRatio = newHeight / startTableHeight;
          Array.from(activeTable.rows).forEach((r, idx) => {
            if (startRowHeights[idx] !== undefined) {
              const rh = Math.max(22, Math.round(startRowHeights[idx] * rowRatio));
              r.style.height = rh + 'px';
            }
          });
        }

        positionTableHandles(activeTable);
        return true;
      }

      if (isTableMoving && activeTable) {
        if (movingPptSlideCard) {
          const nextLeft = startTableLeft + (clientX - startTableDragX);
          const nextTop = startTableTop + (clientY - startTableDragY);
          if (window.DocFlow?.dragPptSlideElementTo) {
            window.DocFlow.dragPptSlideElementTo(movingPptSlideCard, activeTable, nextLeft, nextTop);
          } else {
            activeTable.style.left = Math.round(nextLeft) + 'px';
            activeTable.style.top = Math.round(nextTop) + 'px';
          }
          positionTableHandles(activeTable);
          return true;
        }
        tableMoveHandle.style.left = (clientX - 12) + 'px';
        tableMoveHandle.style.top = (clientY - 12) + 'px';

        const activeRoot = getActiveDocContainer();
        if (!tableGhostIndicator) {
          tableGhostIndicator = document.createElement('span');
          tableGhostIndicator.id = 'dfTableMoveGhost';
          tableGhostIndicator.style.cssText = 'display:inline-block;width:3px;height:24px;vertical-align:middle;background:var(--accent,#0284c7);border-radius:2px;margin:0 4px;box-shadow:0 0 6px var(--accent,#0284c7);pointer-events:none;';
        }

        let range = null;
        if (document.caretRangeFromPoint) {
          range = document.caretRangeFromPoint(clientX, clientY);
        } else if (document.caretPositionFromPoint) {
          const pos = document.caretPositionFromPoint(clientX, clientY);
          if (pos) {
            range = document.createRange();
            range.setStart(pos.offsetNode, pos.offset);
          }
        }

        if (range && activeRoot?.contains(range.commonAncestorContainer) && !activeTable.contains(range.commonAncestorContainer)) {
          try {
            range.insertNode(tableGhostIndicator);
          } catch (_) {}
        } else {
          const el = document.elementFromPoint(clientX, clientY);
          const block = el ? (
            isDocxActive()
              ? (el.closest('#workspace .doc-flow > *') || el.closest('#workspace .doc-flow p, #workspace .doc-flow div, #workspace .doc-flow table, #workspace .doc-flow h1, #workspace .doc-flow h2, #workspace .doc-flow h3'))
              : (el.closest('#editor > *') || el.closest('#editor p, #editor div, #editor table, #editor section, #editor h1, #editor h2, #editor h3'))
          ) : null;
          if (block && activeRoot?.contains(block) && block !== tableGhostIndicator && block !== activeTable && !activeTable.contains(block)) {
            const r = block.getBoundingClientRect();
            if (clientY > r.top + r.height / 2) {
              block.insertAdjacentElement('afterend', tableGhostIndicator);
            } else {
              block.insertAdjacentElement('beforebegin', tableGhostIndicator);
            }
          }
        }
        return true;
      }

      if (resizingCol) {
        const dx = clientX - startX;
        const newWidth = Math.max(30, startWidth + dx);
        if (activeTable && colIndex >= 0) {
          Array.from(activeTable.rows).forEach(r => {
            const c = r.cells[colIndex];
            if (c) {
              c.style.width = newWidth + 'px';
              c.style.minWidth = newWidth + 'px';
            }
          });
          const tRect = activeTable.getBoundingClientRect();
          showResizeGuide(activeTable, true, clientX, clientY, tRect);
        }
        if (activeTable && !activeTable.classList.contains('excel-grid-table')) positionTableHandles(activeTable);
        return true;
      }
      if (resizingRow) {
        const dy = clientY - startY;
        const newHeight = Math.max(22, startHeight + dy);
        if (targetRow) {
          targetRow.style.height = newHeight + 'px';
          Array.from(targetRow.cells).forEach(c => {
            c.style.height = newHeight + 'px';
          });
          if (activeTable) {
            const tRect = activeTable.getBoundingClientRect();
            showResizeGuide(activeTable, false, clientX, clientY, tRect);
          }
        }
        if (activeTable && !activeTable.classList.contains('excel-grid-table')) positionTableHandles(activeTable);
        return true;
      }

      return false;
    };

    document.addEventListener('mousemove', (e) => {
      if (isCornerResizing || isTableMoving || resizingCol || resizingRow) {
        e.preventDefault();
        e.stopPropagation();
        handleTableMove(e.clientX, e.clientY);
        return;
      }
      if (handleTableMove(e.clientX, e.clientY)) return;

      // Check hover over table or near cell borders (buffer zone prevents handle from vanishing prematurely)
      const tbl = e.target.closest?.('table.doc-table, #editor table:not(.excel-grid-table)');
      const isOverHandle = e.target.closest?.('.df-table-move-handle, .df-table-corner-handle, .df-table-delete-btn');

      if (tbl && !tbl.closest('.excel-spreadsheet-container')) {
        activeTable = tbl;
        positionTableHandles(tbl);
      } else if (isOverHandle) {
        if (activeTable) positionTableHandles(activeTable);
      } else if (activeTable) {
        // If user is focused on the table, KEEP handles visible!
        if (isTableFocusedOrActive(activeTable)) {
          positionTableHandles(activeTable);
        } else {
          const r = activeTable.getBoundingClientRect();
          // Buffer zone of 42px around the table so user can easily reach the move handle at r.left - 28px
          const inBufferZone = (
            e.clientX >= r.left - 42 &&
            e.clientX <= r.right + 25 &&
            e.clientY >= r.top - 25 &&
            e.clientY <= r.bottom + 25
          );
          if (!inBufferZone) {
            hideTableHandles();
          }
        }
      } else {
        hideTableHandles();
      }

      if (isSpreadsheetScrolling || Date.now() < excelScrollCooldown) {
        document.body.style.cursor = '';
        if (!resizingCol && !resizingRow) hideResizeGuide();
        return;
      }

      const cell = e.target.closest?.('td, th');
      if (!cell) {
        document.body.style.cursor = '';
        document.body.classList.remove('is-table-resizing-col', 'is-table-resizing-row', 'is-excel-resizing');
        if (!resizingCol && !resizingRow) hideResizeGuide();
        return;
      }
      const cellTable = cell.closest('table.doc-table, #editor table, .excel-grid-table');
      if (!cellTable) {
        document.body.style.cursor = '';
        document.body.classList.remove('is-table-resizing-col', 'is-table-resizing-row', 'is-excel-resizing');
        if (!resizingCol && !resizingRow) hideResizeGuide();
        return;
      }

      const isExcel = cellTable.classList.contains('excel-grid-table') || !!cellTable.closest('.excel-spreadsheet-container') || document.body.dataset.mode === 'excel';

      if (isExcel) {
        // Resizer should ONLY appear when user clicks on a cell or attempts to resize it (Issue 1)
        // Never appear on unclicked cells or headers while scrolling without pointing/clicking any cell
        const isActivelyResizing = resizingCol || resizingRow;
        const isHdr = cell.classList.contains('excel-col-hdr') || cell.classList.contains('excel-row-hdr');
        const isClickedActiveCell = (
          cell === window._activeExcelCell ||
          cell.classList.contains('excel-cell-focus') ||
          cell.classList.contains('excel-cell-selected')
        );

        if (!isActivelyResizing && !isHdr && !isClickedActiveCell) {
          cell.style.cursor = '';
          document.body.style.cursor = '';
          hideResizeGuide();
          return;
        }
      }

      const rect = cell.getBoundingClientRect();
      const edgeThreshold = isExcel ? 6 : 11;
      const nearRight = Math.abs(rect.right - e.clientX) <= edgeThreshold;
      const nearBottom = Math.abs(rect.bottom - e.clientY) <= edgeThreshold;

      if (nearRight) {
        cell.style.cursor = 'col-resize';
        document.body.style.cursor = 'col-resize';
        const tRect = cellTable.getBoundingClientRect();
        showResizeGuide(cellTable, true, rect.right, e.clientY, tRect);
      } else if (nearBottom) {
        cell.style.cursor = 'row-resize';
        document.body.style.cursor = 'row-resize';
        const tRect = cellTable.getBoundingClientRect();
        showResizeGuide(cellTable, false, e.clientX, rect.bottom, tRect);
      } else {
        cell.style.cursor = '';
        document.body.style.cursor = '';
        if (!resizingCol && !resizingRow) {
          hideResizeGuide();
        }
      }
    });

    document.addEventListener('touchmove', (e) => {
      if ((isCornerResizing || isTableMoving || resizingCol || resizingRow) && e.touches && e.touches[0]) {
        if (e.cancelable) e.preventDefault();
        handleTableMove(e.touches[0].clientX, e.touches[0].clientY);
      } else {
        // Touch scrolling in spreadsheet suppresses resizer
        onExcelScroll();
      }
    }, { passive: false });

    document.addEventListener('mousedown', (e) => {
      if (e.target.closest('.df-table-move-handle, .df-table-corner-handle, .df-table-delete-btn')) return;

      const cell = e.target.closest?.('td, th');
      if (!cell) return;
      const tbl = cell.closest('table.doc-table, #editor table, .excel-grid-table');
      if (!tbl) return;

      activeTable = tbl;
      if (!tbl.classList.contains('excel-grid-table')) {
        positionTableHandles(tbl);
      }

      if (isSpreadsheetScrolling || Date.now() < excelScrollCooldown) {
        return;
      }

      const isExcel = tbl.classList.contains('excel-grid-table') || !!tbl.closest('.excel-spreadsheet-container') || document.body.dataset.mode === 'excel';
      if (isExcel) {
        const isHdr = cell.classList.contains('excel-col-hdr') || cell.classList.contains('excel-row-hdr');
        const isClickedActiveCell = (
          cell === window._activeExcelCell ||
          cell.classList.contains('excel-cell-focus') ||
          cell.classList.contains('excel-cell-selected')
        );
        // Only allow resizing on header borders OR currently clicked/selected cell
        if (!isHdr && !isClickedActiveCell) {
          return;
        }
      }

      const rect = cell.getBoundingClientRect();
      const edgeThreshold = isExcel ? 6 : 11;
      const nearRight = Math.abs(rect.right - e.clientX) <= edgeThreshold;
      const nearBottom = Math.abs(rect.bottom - e.clientY) <= edgeThreshold;

      if (nearRight) {
        e.preventDefault();
        e.stopPropagation();
        lockScrollDuringResize();
        colIndex = cell.cellIndex;
        startX = e.clientX;
        startWidth = cell.offsetWidth;
        resizingCol = true;
        document.body.style.cursor = 'col-resize';
        document.body.style.userSelect = 'none';
        document.body.style.webkitUserSelect = 'none';
        document.body.classList.add('is-table-resizing-col');
        if (isExcel) document.body.classList.add('is-excel-resizing');
        saveSnapshot(true);
      } else if (nearBottom) {
        e.preventDefault();
        e.stopPropagation();
        lockScrollDuringResize();
        targetRow = cell.closest('tr');
        startY = e.clientY;
        startHeight = targetRow ? targetRow.offsetHeight : cell.offsetHeight;
        resizingRow = true;
        document.body.style.cursor = 'row-resize';
        document.body.style.userSelect = 'none';
        document.body.style.webkitUserSelect = 'none';
        document.body.classList.add('is-table-resizing-row');
        if (isExcel) document.body.classList.add('is-excel-resizing');
        saveSnapshot(true);
      }
    });

    document.addEventListener('touchstart', (e) => {
      if (e.target.closest('.df-table-move-handle, .df-table-corner-handle, .df-table-delete-btn')) return;
      if (!e.touches || !e.touches[0]) return;
      const touch = e.touches[0];
      const cell = e.target.closest?.('td, th');
      if (!cell) return;
      const tbl = cell.closest('table.doc-table, #editor table, .excel-grid-table');
      if (!tbl) return;

      activeTable = tbl;
      if (!tbl.classList.contains('excel-grid-table')) {
        positionTableHandles(tbl);
      }

      if (isSpreadsheetScrolling || Date.now() < excelScrollCooldown) {
        return;
      }

      const isExcel = tbl.classList.contains('excel-grid-table') || !!tbl.closest('.excel-spreadsheet-container') || document.body.dataset.mode === 'excel';
      if (isExcel) {
        const isHdr = cell.classList.contains('excel-col-hdr') || cell.classList.contains('excel-row-hdr');
        const isClickedActiveCell = (
          cell === window._activeExcelCell ||
          cell.classList.contains('excel-cell-focus') ||
          cell.classList.contains('excel-cell-selected')
        );
        // On mobile touch: touch scrolling must NOT be hijacked by cell borders on unselected cells!
        if (!isHdr && !isClickedActiveCell) {
          return;
        }
      }

      const rect = cell.getBoundingClientRect();
      const touchThreshold = isExcel ? 8 : 22;
      const nearRight = Math.abs(rect.right - touch.clientX) <= touchThreshold;
      const nearBottom = Math.abs(rect.bottom - touch.clientY) <= touchThreshold;

      if (nearRight) {
        if (e.cancelable) e.preventDefault();
        e.stopPropagation();
        lockScrollDuringResize();
        colIndex = cell.cellIndex;
        startX = touch.clientX;
        startWidth = cell.offsetWidth;
        resizingCol = true;
        document.body.style.userSelect = 'none';
        document.body.style.webkitUserSelect = 'none';
        document.body.classList.add('is-table-resizing-col');
        if (isExcel) document.body.classList.add('is-excel-resizing');
        saveSnapshot(true);
      } else if (nearBottom) {
        if (e.cancelable) e.preventDefault();
        e.stopPropagation();
        lockScrollDuringResize();
        targetRow = cell.closest('tr');
        startY = touch.clientY;
        startHeight = targetRow ? targetRow.offsetHeight : cell.offsetHeight;
        resizingRow = true;
        document.body.style.userSelect = 'none';
        document.body.style.webkitUserSelect = 'none';
        document.body.classList.add('is-table-resizing-row');
        if (isExcel) document.body.classList.add('is-excel-resizing');
        saveSnapshot(true);
      }
    }, { passive: false });

    const handleTableEnd = (clientX, clientY) => {
      document.body.style.cursor = '';
      unlockScrollAfterResize();
      document.body.classList.remove('is-excel-resizing', 'is-table-resizing-col', 'is-table-resizing-row');
      hideResizeGuide();

      if (isCornerResizing) {
        isCornerResizing = false;
        notifyChange();
        saveSnapshot(true);
        if (activeTable) positionTableHandles(activeTable);
      }

      if (isTableMoving) {
        isTableMoving = false;
        tableMoveHandle.style.pointerEvents = 'auto';

        if (movingPptSlideCard) {
          movingPptSlideCard = null;
          notifyChange();
          saveSnapshot(true);
          if (activeTable) positionTableHandles(activeTable);
          showToast('Table arranged on slide', 'success');
          return;
        }

        const activeRoot = getActiveDocContainer();
        if (tableGhostIndicator && tableGhostIndicator.parentNode && activeTable) {
          tableGhostIndicator.parentNode.insertBefore(activeTable, tableGhostIndicator);
          tableGhostIndicator.remove();
          tableGhostIndicator = null;
          if (isDocxActive()) window.DocEditor?.repaginate?.();
          showToast('Table repositioned', 'success');
        } else if (activeTable && activeRoot && clientX !== undefined && clientY !== undefined) {
          const el = document.elementFromPoint(clientX, clientY);
          const block = el ? (
            isDocxActive()
              ? (el.closest('#workspace .doc-flow > *') || el.closest('#workspace .doc-flow p, #workspace .doc-flow div, #workspace .doc-flow table, #workspace .doc-flow h1, #workspace .doc-flow h2, #workspace .doc-flow h3'))
              : (el.closest('#editor > *') || el.closest('#editor p, #editor div, #editor table, #editor section, #editor h1, #editor h2, #editor h3'))
          ) : null;
          if (block && activeRoot.contains(block) && block !== activeTable && !activeTable.contains(block)) {
            block.insertAdjacentElement('afterend', activeTable);
            if (isDocxActive()) window.DocEditor?.repaginate?.();
            showToast('Table repositioned', 'success');
          }
        }
        notifyChange();
        saveSnapshot(true);
        if (activeTable) positionTableHandles(activeTable);
      }

      if (resizingCol || resizingRow) {
        resizingCol = null;
        resizingRow = null;
        targetRow = null;
        notifyChange();
        saveSnapshot(true);
        if (activeTable) positionTableHandles(activeTable);
      }
    };

    document.addEventListener('mouseup', (e) => {
      handleTableEnd(e.clientX, e.clientY);
    });

    document.addEventListener('touchend', (e) => {
      const touch = e.changedTouches && e.changedTouches[0];
      handleTableEnd(touch ? touch.clientX : undefined, touch ? touch.clientY : undefined);
    });

    document.addEventListener('touchcancel', () => {
      handleTableEnd();
    });
  }

  // Insert Link
  function setupLinkInsert() {
    const btn = $('#insertLinkBtn') || $('#ribbonInsertLinkBtn');
    const insertBtn = $('#linkInsert');
    const linkUrlInput = $('#linkUrl');
    const linkTextInput = $('#linkText');

    if (btn) {
      btn.addEventListener('click', () => {
        if (window.DocFlow.currentMode !== 'edit') {
          showToast('Open a document in edit mode first', 'info');
          return;
        }
        saveSelection();
        const sel = window.getSelection();
        linkTextInput.value = sel ? sel.toString() : '';
        linkUrlInput.value = '';
        openModal('#linkModal');
      });
    }

    if (insertBtn) {
      insertBtn.addEventListener('click', () => {
        let url = linkUrlInput.value.trim();
        const text = linkTextInput.value.trim() || url;
        if (!url) {
          showToast('Please enter a URL', 'warning');
          return;
        }
        if (!isUrlSafe(url)) {
          showToast('This URL scheme is not allowed', 'error');
          return;
        }
        if (!/^[a-z][a-z0-9+.-]*:/i.test(url) && !url.startsWith('/') && !url.startsWith('#')) {
          url = 'https://' + url;
        }

        closeModal('#linkModal');
        const linkHtml = `<a href="${escHtml(url)}" target="_blank" rel="noopener">${escHtml(text)}</a>`;
        insertHtmlAtCursor(linkHtml);
        showToast('Link inserted', 'success');
      });

      linkUrlInput.addEventListener('keydown', e => {
        if (e.key === 'Enter') {
          e.preventDefault();
          insertBtn.click();
        }
      });
    }
  }

  // Insert Horizontal Rule with Full Customization (Issue 4) & Blockquote
  function setupHrAndQuote() {
    ($('#insertHrBtn') || $('#ribbonInsertHrBtn'))?.addEventListener('click', () => {
      if (window.DocFlow.currentMode !== 'edit') return;
      openLineModal();
    });

    // Line Modal Controls
    $('#lineWidthSelect')?.addEventListener('change', updateLinePreview);
    $('#lineHeightSelect')?.addEventListener('change', updateLinePreview);
    $('#lineStyleSelect')?.addEventListener('change', updateLinePreview);
    $('#lineAlignSelect')?.addEventListener('change', updateLinePreview);
    $('#lineColorInput')?.addEventListener('input', updateLinePreview);

    $('#lineCancelBtn')?.addEventListener('click', () => {
      window.DocFlow.UI?.closeModal('#lineModal');
    });

    $('#lineInsertBtn')?.addEventListener('click', () => {
      insertCustomLine();
    });
  }

  function openLineModal() {
    window.DocFlow.UI?.openModal('#lineModal');
    updateLinePreview();
  }

  function updateLinePreview() {
    const width = $('#lineWidthSelect')?.value || '100%';
    const height = $('#lineHeightSelect')?.value || '2px';
    const style = $('#lineStyleSelect')?.value || 'solid';
    const align = $('#lineAlignSelect')?.value || 'center';
    const color = $('#lineColorInput')?.value || '#e2e8f0';

    const hexLabel = $('#lineColorHex');
    if (hexLabel) hexLabel.textContent = color;

    const preview = $('#linePreviewBox');
    if (preview) {
      preview.style.width = width;
      preview.style.height = height;
      preview.style.border = 'none';
      preview.style.borderTop = `${height} ${style} ${color}`;
      preview.style.margin = align === 'left' ? '0 auto 0 0' : (align === 'right' ? '0 0 0 auto' : '0 auto');
      preview.style.backgroundColor = style === 'solid' ? color : 'transparent';
    }
  }

  function insertCustomLine() {
    const width = $('#lineWidthSelect')?.value || '100%';
    const height = $('#lineHeightSelect')?.value || '2px';
    const style = $('#lineStyleSelect')?.value || 'solid';
    const align = $('#lineAlignSelect')?.value || 'center';
    const color = $('#lineColorInput')?.value || '#e2e8f0';

    const marginStyle = align === 'left' ? 'margin: 18px auto 18px 0;' : (align === 'right' ? 'margin: 18px 0 18px auto;' : 'margin: 18px auto;');
    const hrHtml = `<hr class="doc-custom-line" style="width:${width};height:${height};border:none;border-top:${height} ${style} ${color};background-color:${style === 'solid' ? color : 'transparent'};${marginStyle}"><p><br></p>`;

    insertHtmlAtCursor(hrHtml);
    window.DocFlow.UI?.closeModal('#lineModal');
    notifyChange();
    showToast('Customized line inserted', 'success');
  }

  // Set Font Size (Arbitrary number — points 'pt' in Word/DOCX mode, pixels 'px' elsewhere)
  function setFontSize(val) {
    if (document.body.classList.contains('reading-mode') || window.DocFlow.currentMode !== 'edit' || !editor) return;
    const docxMode = isDocxActive();
    const size = Math.max(1, parseInt(val, 10) || (docxMode ? 11 : 15));
    const unit = docxMode ? 'pt' : 'px';

    if (docxMode) {
      const wp = document.getElementById('wordpageApp');
      if (wp) wp.dataset.docxFontPt = String(size);
      const curFlow = window.DocEditor?.getActiveFlow?.();
      const sNow = window.getSelection();
      if (!sNow || !sNow.rangeCount || !sNow.getRangeAt(0).commonAncestorContainer?.closest?.('.doc-flow')) {
        restoreSelection();
      }
      const sAfter = window.getSelection();
      if (curFlow && (!sAfter || !sAfter.rangeCount || !sAfter.getRangeAt(0).commonAncestorContainer?.closest?.('.doc-flow'))) {
        try { curFlow.focus({ preventScroll: true }); } catch (_) { curFlow.focus(); }
        const firstBlk = curFlow.firstElementChild || curFlow;
        const r = document.createRange();
        r.setStart(firstBlk, 0);
        r.collapse(true);
        sAfter?.removeAllRanges();
        sAfter?.addRange(r);
      }
    } else {
      focusEditor();
    }

    const excelCells = getSelectedExcelCells();
    if (excelCells.length > 0) {
      saveSnapshot();
      excelCells.forEach(c => { c.style.fontSize = size + 'px'; });
      const fontSizeInput = $('#fontSizeInput');
      if (fontSizeInput) fontSizeInput.value = size;
      notifyChange();
      saveSnapshot();
      return;
    }

    const fontSizeInput = $('#fontSizeInput');
    if (fontSizeInput) fontSizeInput.value = size;

    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;

    const range = sel.getRangeAt(0);

    if (range.collapsed) {
      if (docxMode) {
        let anc = range.startContainer;
        if (anc.nodeType === Node.TEXT_NODE) anc = anc.parentElement;
        const blk = anc?.closest?.('.doc-flow > p, .doc-flow > li, .doc-flow > div:not(.doc-page-break)');
        if (blk && blk.textContent.replace(/[\u200B\s]/g, '') === '') {
          blk.style.fontSize = size + unit;
          window.DocEditor?.repaginate?.(true);
          notifyChange();
          return;
        }
      }
      // Caret is collapsed inside text: insert a styled span containing zero-width space
      const span = document.createElement('span');
      span.style.fontSize = size + unit;
      span.innerHTML = '&#8203;';
      insertNodeAtCursor(span);

      const newRange = document.createRange();
      newRange.setStart(span.firstChild, 1);
      newRange.setEnd(span.firstChild, 1);
      sel.removeAllRanges();
      sel.addRange(newRange);
      savedSelection = newRange.cloneRange();
      if (docxMode) window.DocEditor?.repaginate?.(true);
      return;
    }

    // Text is selected:
    // Execute fontSize command then replace resultant font/span elements with custom size
    try {
      document.execCommand('styleWithCSS', false, true);
    } catch (e) { }

    try {
      document.execCommand('fontSize', false, '7');
    } catch (e) { }

    // Locate all newly created font/span elements with size 7 / xxx-large
    const sizeRoot = (docxMode ? getDocxWorkspace() : null) || editor;
    const fontNodes = sizeRoot.querySelectorAll('font[size="7"], [style*="-webkit-xxx-large"], [style*="xxx-large"]');
    fontNodes.forEach(node => {
      node.removeAttribute('size');
      node.style.fontSize = size + unit;
    });

    if (docxMode && sel.rangeCount) {
      const selR = sel.getRangeAt(0);
      sizeRoot.querySelectorAll('.doc-flow > p, .doc-flow > li').forEach(blk => {
        try {
          if (selR.intersectsNode(blk) && blk.textContent.replace(/[\u200B\s]/g, '') === '') {
            blk.style.fontSize = size + unit;
          }
        } catch (_) { }
      });
    }

    notifyChange();
    updateToolbarState();
    if (docxMode) window.DocEditor?.repaginate?.(true);
    showToast(`Font size set to ${size}${unit}`, 'info');
  }

  // Bullet and Numbering List Style Applicator
  function applyListStyle(type) {
    if (document.body.classList.contains('reading-mode') || window.DocFlow.currentMode !== 'edit' || !editor) return;
    focusEditor();

    const isOrdered = ['decimal', 'lower-alpha', 'upper-alpha', 'lower-roman', 'upper-roman'].includes(type);
    const cmd = isOrdered ? 'insertOrderedList' : 'insertUnorderedList';

    // Check if current selection is already in a matching list
    const sel = window.getSelection();
    let currentList = null;
    if (sel && sel.rangeCount) {
      let node = sel.getRangeAt(0).commonAncestorContainer;
      if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;
      currentList = node.closest(isOrdered ? 'ol' : 'ul');
    }

    if (!currentList) {
      document.execCommand(cmd, false, null);
      const selAfter = window.getSelection();
      if (selAfter && selAfter.rangeCount) {
        let n = selAfter.getRangeAt(0).commonAncestorContainer;
        if (n.nodeType === Node.TEXT_NODE) n = n.parentElement;
        currentList = n.closest(isOrdered ? 'ol' : 'ul');
      }
    }

    if (currentList) {
      currentList.classList.remove('list-circle', 'list-square', 'list-disc', 'list-arrow', 'list-check',
        'list-diamond', 'list-star', 'list-dash',
        'list-lower-alpha', 'list-upper-alpha', 'list-lower-roman', 'list-upper-roman', 'list-decimal');

      currentList.classList.add('list-' + type);
      currentList.setAttribute('data-list', type);

      if (type === 'arrow') {
        currentList.style.listStyleType = "'➔ '";
      } else if (type === 'check') {
        currentList.style.listStyleType = "'✓ '";
      } else if (type === 'diamond') {
        currentList.style.listStyleType = "'◆ '";
      } else if (type === 'star') {
        currentList.style.listStyleType = "'★ '";
      } else if (type === 'dash') {
        currentList.style.listStyleType = "'– '";
      } else {
        currentList.style.listStyleType = type;
      }

      if (isOrdered) {
        const typeAttr = type === 'decimal' ? '1'
          : type === 'lower-alpha' ? 'a'
          : type === 'upper-alpha' ? 'A'
          : type === 'lower-roman' ? 'i'
          : 'I';
        currentList.setAttribute('type', typeAttr);
      }
    }

    notifyChange();
    updateToolbarState();
    if (isDocxActive()) window.DocEditor?.repaginate?.();
    showToast(`List style applied: ${type}`, 'info');
  }

  // Line Spacing Applicator
  function applyLineSpacing(spacing) {
    if (document.body.classList.contains('reading-mode') || window.DocFlow.currentMode !== 'edit') return;
    if (isDocxActive()) {
      window.DocEditor?.setLineSpacing?.(spacing);
      notifyChange();
      return;
    }
    if (!editor) return;
    focusEditor();
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) return;

    let node = sel.getRangeAt(0).commonAncestorContainer;
    if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;

    const block = node.closest('p, div, h1, h2, h3, h4, li, blockquote') || editor;
    if (block) {
      block.style.lineHeight = spacing;
      notifyChange();
      // showToast(`Line spacing set to ${spacing}`, 'info');
    }
  }

  function executeClearFormatting() {
    closeModal('#clearFormatModal');
    clearFormatting();
  }

  // Change Case (Sentence, lower, UPPER, Title)
  function changeTextCase(mode) {
    if (document.body.classList.contains('reading-mode') || window.DocFlow.currentMode !== 'edit' || !editor) return;
    restoreSelection();
    let sel = window.getSelection();
    if (!sel || !sel.rangeCount || sel.isCollapsed) {
      showToast('Select text first to change case', 'info');
      return;
    }

    const text = sel.toString();
    if (!text || !text.trim()) {
      showToast('Select text first to change case', 'info');
      return;
    }

    let transformed = text;
    if (mode === 'upper') {
      transformed = text.toUpperCase();
    } else if (mode === 'lower') {
      transformed = text.toLowerCase();
    } else if (mode === 'title') {
      transformed = text.replace(/\w\S*/g, w => w.charAt(0).toUpperCase() + w.substr(1).toLowerCase());
    } else if (mode === 'sentence') {
      transformed = text.toLowerCase().replace(/(^\s*\w|[.!?]\s*\w)/g, c => c.toUpperCase());
    }

    insertHtmlAtCursor(escHtml(transformed).replace(/\n/g, '<br>'));
    notifyChange();
    $('#casePopover')?.classList.remove('show');
    showToast(`Converted to ${mode} case`, 'info');
  }

  // Format Painter (Copy and paste styles, applicable to selections and new text, double-click resets to default)
  let copiedFormatStyle = null;
  let isFormatPainterActive = false;

  function toggleFormatPainter() {
    if (document.body.classList.contains('reading-mode') || window.DocFlow.currentMode !== 'edit') return;
    const activeContainer = getActiveDocContainer() || editor;
    if (!activeContainer) return;
    if (isFormatPainterActive) {
      resetFormatPainter();
      showToast('Format Painter: OFF', 'info');
      return;
    }
    const sel = window.getSelection();
    let el = null;
    if (sel && sel.rangeCount > 0) {
      const node = sel.anchorNode;
      el = node ? (node.nodeType === 1 ? node : node.parentElement) : null;
    }
    const activeRoot = getActiveDocRoot() || editor;
    if (!el || el === editor || el.classList?.contains('doc-flow')) {
      el = activeRoot.querySelector('p, h1, h2, h3, span, strong, em') || activeRoot;
    }

    const comp = window.getComputedStyle(el);
    copiedFormatStyle = {
      fontFamily: comp.fontFamily,
      fontSize: comp.fontSize,
      fontWeight: comp.fontWeight,
      fontStyle: comp.fontStyle,
      color: comp.color,
      backgroundColor: comp.backgroundColor,
      textDecoration: comp.textDecoration
    };

    isFormatPainterActive = true;
    const painterBtn = $('#formatPainterBtn');
    painterBtn?.classList.add('active');
    activeContainer.style.cursor = 'copy';
    document.body.style.cursor = 'copy';
    showToast('Format Painter: ON (Select text to paint; click again or dblclick to turn OFF)', 'info');
  }

  function resetFormatPainter() {
    copiedFormatStyle = null;
    isFormatPainterActive = false;
    const painterBtn = $('#formatPainterBtn');
    painterBtn?.classList.remove('active');
    if (editor) editor.style.cursor = '';
    const ws = getDocxWorkspace();
    if (ws) ws.style.cursor = '';
    document.body.style.cursor = '';
    showToast('Format painter reset to normal/default', 'info');
  }

  function applyFormatPainterToSelection() {
    if (!isFormatPainterActive || !copiedFormatStyle) return;
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || !isNodeInActiveDoc(sel.getRangeAt(0).commonAncestorContainer)) return;

    if (!sel.isCollapsed) {
      // Highlighted selection: Apply formatting to selected text
      const span = document.createElement('span');
      span.style.fontFamily = copiedFormatStyle.fontFamily;
      span.style.fontSize = copiedFormatStyle.fontSize;
      span.style.fontWeight = copiedFormatStyle.fontWeight;
      span.style.fontStyle = copiedFormatStyle.fontStyle;
      span.style.color = copiedFormatStyle.color;
      if (copiedFormatStyle.backgroundColor && copiedFormatStyle.backgroundColor !== 'rgba(0, 0, 0, 0)') {
        span.style.backgroundColor = copiedFormatStyle.backgroundColor;
      }
      span.style.textDecoration = copiedFormatStyle.textDecoration;

      const range = sel.getRangeAt(0);
      const contents = range.extractContents();
      span.appendChild(contents);
      range.insertNode(span);
      notifyChange();
      showToast('Formatting applied to selection', 'success');
    } else {
      // Collapsed cursor: Apply formatting for next typing
      const span = document.createElement('span');
      span.style.fontFamily = copiedFormatStyle.fontFamily;
      span.style.fontSize = copiedFormatStyle.fontSize;
      span.style.fontWeight = copiedFormatStyle.fontWeight;
      span.style.fontStyle = copiedFormatStyle.fontStyle;
      span.style.color = copiedFormatStyle.color;
      if (copiedFormatStyle.backgroundColor && copiedFormatStyle.backgroundColor !== 'rgba(0, 0, 0, 0)') {
        span.style.backgroundColor = copiedFormatStyle.backgroundColor;
      }
      span.style.textDecoration = copiedFormatStyle.textDecoration;
      span.innerHTML = '&#8203;'; // Zero-width space

      const range = sel.getRangeAt(0);
      range.insertNode(span);

      const newRange = document.createRange();
      newRange.setStart(span.firstChild, 1);
      newRange.collapse(true);
      sel.removeAllRanges();
      sel.addRange(newRange);
      notifyChange();
      showToast('Format ready for next typing', 'info');
    }
  }

  // Sort Selected Lines or Table Rows Alphabetically (Issue 1.3 & 1.5: Ascending or Descending)
  function sortSelectedTextOrTable(direction = 'asc') {
    if (document.body.classList.contains('reading-mode') || window.DocFlow.currentMode !== 'edit') return;
    if (!editor && !isDocxActive()) return;
    const isDesc = direction === 'desc';
    const sel = window.getSelection();

    let node = sel && sel.rangeCount ? sel.anchorNode : null;
    if (node && node.nodeType === 3) node = node.parentElement;
    const activeExcelCell = window._activeExcelCell || document.querySelector('.excel-grid-table td.excel-cell-selected');
    const table = (node ? node.closest('table') : null) ||
                  (activeExcelCell ? activeExcelCell.closest('table') : null) ||
                  document.querySelector('.excel-spreadsheet-container .excel-grid-table') ||
                  (isDocxActive() ? getDocxWorkspace()?.querySelector('.doc-flow table') : document.querySelector('#editor table'));

    if (table) {
      saveSnapshot(true);
      const isExcel = table.classList.contains('excel-grid-table');
      const tbody = table.querySelector('tbody') || table;
      const allRows = Array.from(tbody.querySelectorAll('tr'));
      if (allRows.length <= 1) {
        showToast('Table needs 2 or more rows to sort', 'info');
        return;
      }

      let cell = (node ? node.closest('td, th') : null) || activeExcelCell;
      if (!cell && table) {
        cell = table.querySelector('td.excel-cell-selected') || table.querySelector('tbody td');
      }
      let colIndex = cell ? cell.cellIndex : 1;
      if (isExcel && colIndex === 0) colIndex = 1; // Col 0 is row header in Excel

      const selectedCells = isExcel ? (window.DocFlow.getSelectedExcelCells ? window.DocFlow.getSelectedExcelCells() : []) : [];
      const selectedRowSet = new Set(selectedCells.map(c => c.closest('tr')).filter(Boolean));
      const hasSpecificSelection = selectedRowSet.size > 1;

      let headerRow = null;
      let rowsToSort = [];

      if (hasSpecificSelection) {
        rowsToSort = allRows.filter(r => selectedRowSet.has(r));
      } else if (isExcel) {
        headerRow = allRows[0];
        rowsToSort = allRows.slice(1);
      } else {
        const firstRowHasTh = allRows[0].querySelector('th');
        headerRow = firstRowHasTh ? allRows[0] : null;
        rowsToSort = headerRow ? allRows.slice(1) : allRows;
      }

      // Sort data rows in place.
      // Empty cells/rows MUST ALWAYS stay at the bottom, in both asc and desc!
      rowsToSort.sort((a, b) => {
        const textA = (a.cells[colIndex]?.textContent || '').trim();
        const textB = (b.cells[colIndex]?.textContent || '').trim();

        if (!textA && !textB) return 0;
        if (!textA) return 1;
        if (!textB) return -1;

        return isDesc
          ? textB.localeCompare(textA, undefined, { numeric: true, sensitivity: 'base' })
          : textA.localeCompare(textB, undefined, { numeric: true, sensitivity: 'base' });
      });

      if (hasSpecificSelection) {
        const sortedIndices = allRows.map((r, i) => selectedRowSet.has(r) ? i : -1).filter(i => i !== -1);
        sortedIndices.forEach((pos, idx) => {
          allRows[pos] = rowsToSort[idx];
        });
        allRows.forEach(r => tbody.appendChild(r));
      } else {
        if (headerRow) tbody.appendChild(headerRow);
        rowsToSort.forEach(r => tbody.appendChild(r));
      }

      // Re-index row headers consecutively (1, 2, 3...) AND update cell coordinates
      if (isExcel) {
        const theadThs = Array.from(table.querySelectorAll('thead th.excel-col-hdr'));
        const getColLetter = (cIdx) => {
          if (theadThs[cIdx - 1]) return theadThs[cIdx - 1].textContent.trim();
          let letter = '';
          let temp = cIdx - 1;
          while (temp >= 0) {
            letter = String.fromCharCode((temp % 26) + 65) + letter;
            temp = Math.floor(temp / 26) - 1;
          }
          return letter || 'A';
        };

        Array.from(tbody.querySelectorAll('tr')).forEach((r, idx) => {
          const rowNum = idx + 1;
          r.dataset.row = rowNum;
          const rh = r.querySelector('.excel-row-hdr');
          if (rh) {
            rh.textContent = rowNum;
            rh.dataset.row = rowNum;
          }
          // Update all data cells in this row to strictly reflect their true geometric coordinate
          const tds = Array.from(r.querySelectorAll('td'));
          tds.forEach((td, cIdx) => {
            const colLetter = getColLetter(cIdx + 1);
            td.dataset.coord = `${colLetter}${rowNum}`;
          });
        });

        // Update coordinate box to active cell's coordinate
        if (window._activeExcelCell && table.contains(window._activeExcelCell)) {
          const coordBox = table.closest('.excel-spreadsheet-container')?.querySelector('.excel-coord-box');
          if (coordBox) coordBox.value = window._activeExcelCell.dataset.coord || '';
        }
      }

      notifyChange();
      saveSnapshot(true);
      if (isDocxActive()) window.DocEditor?.repaginate?.();
      showToast(`Sorted spreadsheet data ${isDesc ? 'Descending (Z to A)' : 'Ascending (A to Z)'} on Column ${colIndex}`, 'success');
      return;
    }

    if (sel && !sel.isCollapsed && sel.toString().trim()) {
      const range = sel.getRangeAt(0);

      // 1. Check if selection is inside or spans a bullet/numbered list (ul or ol) (Issue 2.b)
      let list = node ? node.closest('ul, ol') : null;
      if (!list && range) {
        const common = range.commonAncestorContainer;
        list = common.closest ? common.closest('ul, ol') : common.parentElement?.closest('ul, ol');
      }

      if (list) {
        saveSnapshot(true);
        const allLis = Array.from(list.querySelectorAll(':scope > li'));
        let lisToSort = allLis.filter(li => range.intersectsNode(li));
        if (lisToSort.length <= 1) {
          lisToSort = allLis;
        }
        if (lisToSort.length > 1) {
          lisToSort.sort((a, b) => {
            const textA = (a.textContent || '').trim();
            const textB = (b.textContent || '').trim();
            return isDesc
              ? textB.localeCompare(textA, undefined, { numeric: true, sensitivity: 'base' })
              : textA.localeCompare(textB, undefined, { numeric: true, sensitivity: 'base' });
          });

          // Re-insert sorted lis at their original positions without destroying bullets/numbers
          const indices = allLis.map((li, idx) => lisToSort.includes(li) ? idx : -1).filter(i => i !== -1);
          indices.forEach((pos, idx) => {
            allLis[pos] = lisToSort[idx];
          });
          allLis.forEach(li => list.appendChild(li));

          notifyChange();
          saveSnapshot(true);
          if (isDocxActive()) window.DocEditor?.repaginate?.();
          showToast(`Sorted ${lisToSort.length} list items ${isDesc ? 'Descending (Z to A)' : 'Ascending (A to Z)'}`, 'success');
          return;
        }
      }

      // 2. Check if multiple distinct paragraphs or blocks are selected
      if (range) {
        const editorEl = getActiveDocRoot() || editor || document.getElementById('editor');
        const blocks = [];
        const walker = document.createTreeWalker(range.commonAncestorContainer, NodeFilter.SHOW_ELEMENT, null);
        let el = walker.currentNode;
        while (el) {
          if (range.intersectsNode(el) && ['p', 'div', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6'].includes(el.tagName.toLowerCase()) && !el.classList?.contains('doc-flow')) {
            if (el.parentElement === range.commonAncestorContainer || (editorEl && el.parentElement === editorEl) || el.parentElement?.classList?.contains('doc-flow') || el.parentElement?.classList?.contains('page-sheet') || el.parentElement?.classList?.contains('editor-page')) {
              if (!blocks.includes(el)) blocks.push(el);
            }
          }
          el = walker.nextNode();
        }

        if (blocks.length > 1) {
          saveSnapshot(true);
          const parent = blocks[0].parentElement;
          const refNode = blocks[blocks.length - 1].nextSibling;
          blocks.sort((a, b) => {
            const textA = (a.textContent || '').trim();
            const textB = (b.textContent || '').trim();
            return isDesc
              ? textB.localeCompare(textA, undefined, { numeric: true, sensitivity: 'base' })
              : textA.localeCompare(textB, undefined, { numeric: true, sensitivity: 'base' });
          });
          blocks.forEach(b => parent.insertBefore(b, refNode));
          notifyChange();
          saveSnapshot(true);
          if (isDocxActive()) window.DocEditor?.repaginate?.();
          showToast(`Sorted ${blocks.length} paragraphs ${isDesc ? 'Descending (Z to A)' : 'Ascending (A to Z)'}`, 'success');
          return;
        }
      }

      // 3. Fallback for text lines within a single block
      saveSnapshot(true);
      const text = sel.toString();
      const lines = text.split(/\r?\n/).filter(l => l.trim().length > 0);
      if (lines.length <= 1) {
        showToast('Select multiple lines or list items to sort', 'info');
        return;
      }
      lines.sort((a, b) => {
        return isDesc
          ? b.trim().localeCompare(a.trim(), undefined, { numeric: true })
          : a.trim().localeCompare(b.trim(), undefined, { numeric: true });
      });
      insertHtmlAtCursor(lines.map(l => escHtml(l)).join('<br>'));
      notifyChange();
      saveSnapshot(true);
      showToast(`Sorted ${lines.length} lines ${isDesc ? 'Descending (Z to A)' : 'Ascending (A to Z)'}`, 'success');
      return;
    }

    showToast('Select lines of text or click inside a table to sort', 'info');
  }

  // Apply Colorful Text Shadows (Issue 2)
  function applyTextShadow(shadowValue) {
    if (document.body.classList.contains('reading-mode') || window.DocFlow.currentMode !== 'edit' || !editor) return;
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount) {
      showToast('Select text first to apply text shadow', 'info');
      return;
    }

    if (!shadowValue || shadowValue === 'none') {
      const parentSpan = sel.anchorNode?.parentElement;
      if (parentSpan && parentSpan.tagName === 'SPAN' && parentSpan.style.textShadow) {
        parentSpan.style.textShadow = '';
        notifyChange();
        showToast('Text shadow removed', 'info');
        return;
      }
      const range = sel.getRangeAt(0);
      const ancestor = range.commonAncestorContainer.nodeType === 1 ? range.commonAncestorContainer : range.commonAncestorContainer.parentElement;
      const shadowSpan = ancestor?.closest?.('span[style*="text-shadow"]');
      if (shadowSpan) {
        shadowSpan.style.textShadow = '';
        notifyChange();
        showToast('Text shadow removed', 'info');
        return;
      }
      showToast('No shadow found on selection', 'info');
      return;
    }

    if (sel.isCollapsed) {
      showToast('Highlight text first to apply colorful shadow', 'info');
      return;
    }

    saveSnapshot();
    const range = sel.getRangeAt(0);
    const parentSpan = sel.anchorNode?.parentElement;
    if (parentSpan && parentSpan.tagName === 'SPAN' && parentSpan.textContent === sel.toString()) {
      parentSpan.style.textShadow = shadowValue;
      notifyChange();
      showToast('Applied colorful text shadow', 'success');
      return;
    }

    const span = document.createElement('span');
    span.style.textShadow = shadowValue;
    const contents = range.extractContents();
    span.appendChild(contents);
    range.insertNode(span);
    notifyChange();
    showToast('Applied colorful text shadow', 'success');
  }

  // Toggle PowerPoint-Style Text Drop Shadow (Issue 3 replacement / backward compatibility)
  function toggleTextShadow() {
    applyTextShadow('2px 2px 4px rgba(0, 0, 0, 0.45)');
  }

  // Word Wrap Toggle (Notepad style — expands editor page width when unwrapped)
  function toggleWordWrap() {
    const targetWrapEl = isDocxActive() ? getActiveDocRoot() : editor;
    if (!targetWrapEl) return;
    const btn = $('#wordWrapBtn');
    const isNowrap = targetWrapEl.classList.contains('no-wrap-mode') || targetWrapEl.style.whiteSpace === 'nowrap';
    const flows = isDocxActive() ? (window.DocEditor?.getAllFlows?.() || [targetWrapEl]) : [targetWrapEl];
    if (isNowrap) {
      flows.forEach(el => {
        el.classList.remove('no-wrap-mode');
        el.style.whiteSpace = 'normal';
        el.style.wordBreak = 'break-word';
      });
      btn?.classList.remove('active');
      showToast('Word Wrap: ON', 'info');
    } else {
      flows.forEach(el => {
        el.classList.add('no-wrap-mode');
        el.style.whiteSpace = 'pre';
        el.style.wordBreak = 'normal';
      });
      btn?.classList.add('active');
      showToast('Word Wrap: OFF (Page auto-expands & scrolls horizontally)', 'info');
    }
    notifyChange();
    if (isDocxActive()) window.DocEditor?.repaginate?.();
  }

  // Column Break insertion (Custom visual separator line in editor, break in print)
  function insertColumnBreak() {
    if (document.body.classList.contains('reading-mode') || window.DocFlow.currentMode !== 'edit' || !editor) {
      showToast('Open a document in edit mode first', 'info');
      return;
    }
    const html = '<div class="doc-column-break" contenteditable="false"><i class="fas fa-arrows-split-up-and-left" style="margin-right:6px;"></i>Column Break</div><p><br></p>';
    insertHtmlAtCursor(html);
    notifyChange();
    showToast('Column break inserted (content flows to next column)', 'info');
  }

  // Floating Link Bubble
  let activeLinkBubble = null;
  function removeLinkBubble() {
    if (activeLinkBubble) {
      activeLinkBubble.remove();
      activeLinkBubble = null;
    }
  }

  function showLinkBubble(anchor, href) {
    removeLinkBubble();

    const bubble = document.createElement('div');
    bubble.className = 'df-link-bubble';
    bubble.innerHTML = `
      <a href="${escHtml(href)}" target="_blank" rel="noopener" title="${escHtml(href)}">${escHtml(href)}</a>
      <button type="button" class="df-link-open-btn" title="Open Link in new tab"><i class="fas fa-arrow-up-right-from-square"></i> Open</button>
      <button type="button" class="df-link-unlink-btn" title="Remove hyperlink"><i class="fas fa-link-slash"></i> Unlink</button>
    `;

    document.body.appendChild(bubble);
    activeLinkBubble = bubble;

    const rect = anchor.getBoundingClientRect();
    const bubbleRect = bubble.getBoundingClientRect();

    let top = rect.bottom + 6;
    let left = rect.left;
    if (left + bubbleRect.width > window.innerWidth - 12) {
      left = window.innerWidth - bubbleRect.width - 12;
    }
    if (left < 10) left = 10;
    if (top + bubbleRect.height > window.innerHeight - 10) {
      top = rect.top - bubbleRect.height - 6;
    }

    bubble.style.top = top + 'px';
    bubble.style.left = left + 'px';

    bubble.querySelector('.df-link-open-btn').addEventListener('click', e => {
      e.stopPropagation();
      window.open(href, '_blank', 'noopener,noreferrer');
      removeLinkBubble();
    });

    bubble.querySelector('.df-link-unlink-btn').addEventListener('click', e => {
      e.stopPropagation();
      const text = anchor.textContent;
      anchor.replaceWith(document.createTextNode(text));
      removeLinkBubble();
      notifyChange();
      showToast('Hyperlink removed', 'info');
    });
  }

  // Write After Any Visual Element (Shape, Image, Chart, Table, Note)
  function writeAfterElement(visualTarget) {
    if (document.body.classList.contains('reading-mode') || !visualTarget || !editor) return false;
    if (window.DocFlow.currentMode !== 'edit') return false;

    // Handle PPTX slide card
    const slideCard = visualTarget.closest?.('.pptx-slide-card') || editor.querySelector('.pptx-slide-wrapper.active-slide .pptx-slide-card');
    if (slideCard) {
      saveSnapshot(true);
      const vRect = visualTarget.getBoundingClientRect();
      const sRect = slideCard.getBoundingClientRect();
      const clickX = Math.max(24, Math.min(sRect.width - 200, Math.round(vRect.left - sRect.left)));
      const clickY = Math.max(24, Math.min(sRect.height - 50, Math.round(vRect.bottom - sRect.top + 10)));

      const newBox = document.createElement('div');
      newBox.className = 'slide-content-box pptx-slide-body';
      newBox.contentEditable = 'true';
      newBox.style.cssText = `position:absolute;left:${clickX}px;top:${clickY}px;min-width:160px;min-height:36px;outline:none;font-size:18px;color:var(--text-primary);z-index:15;padding:6px 10px;box-sizing:border-box;border:1.5px dashed var(--accent, #0284c7);border-radius:6px;`;
      newBox.innerHTML = '<p><br></p>';
      slideCard.appendChild(newBox);

      // Deselect image
      window.DocFlow.ImageManager?.deselectImage?.();

      const p = newBox.querySelector('p') || newBox;
      const range = document.createRange();
      range.setStart(p, 0);
      range.collapse(true);
      const sel = window.getSelection();
      if (sel) {
        sel.removeAllRanges();
        sel.addRange(range);
        savedSelection = range.cloneRange();
      }
      newBox.focus();
      focusEditor(true);
      notifyChange();
      saveSnapshot(true);
      showToast('Text box added below element', 'success');
      return true;
    }

    // Flow document: DOCX, MD, HTML, TXT
    saveSnapshot(true);
    const activeRoot = getActiveDocRoot() || editor;
    const page = visualTarget.closest?.('.doc-flow, .page-sheet, .editor-page') || activeRoot;

    // Find root block containing the visual element or the element itself
    let blockContainer = visualTarget;
    while (blockContainer.parentElement && blockContainer.parentElement !== page && blockContainer.parentElement !== activeRoot && blockContainer.parentElement !== editor) {
      blockContainer = blockContainer.parentElement;
    }

    let nextEl = blockContainer.nextElementSibling;
    let targetP = null;
    if (nextEl && nextEl.tagName === 'P' && (nextEl.textContent.trim() === '' || nextEl.innerHTML === '<br>')) {
      targetP = nextEl;
    } else {
      targetP = document.createElement('p');
      targetP.innerHTML = '<br>';
      blockContainer.insertAdjacentElement('afterend', targetP);
    }

    // Deselect image to hide handles and floating toolbar
    window.DocFlow.ImageManager?.deselectImage?.();

    const r = document.createRange();
    r.setStart(targetP, 0);
    r.collapse(true);
    const s = window.getSelection();
    if (s) {
      s.removeAllRanges();
      s.addRange(r);
      savedSelection = r.cloneRange();
    }
    if (isDocxActive()) window.DocEditor?.focus?.();
    else editor.focus();
    try { targetP.focus(); } catch (_) {}
    focusEditor(true);
    try { targetP.scrollIntoView({ block: 'nearest', behavior: 'smooth' }); } catch (_) {}
    if (isDocxActive()) window.DocEditor?.repaginate?.();
    notifyChange();
    saveSnapshot(true);
    showToast('Ready to write after element', 'info');
    return true;
  }

  // Setup Toolbar Controls
  function initEditor() {
    if (!editor) return;

    // Formatting Buttons (data-cmd)
    $$('.fmt-btn[data-cmd]').forEach(btn => {
      btn.addEventListener('mousedown', e => {
        saveSelection();
        e.preventDefault();
      });
      btn.addEventListener('click', () => {
        execCmd(btn.dataset.cmd);
      });
    });

    // Clear All Formatting (Problem 1.6 & 5: With warning confirmation dialog)
    $('#removeFormatBtn')?.addEventListener('click', () => {
      openModal('#clearFormatModal');
    });
    $('#clearFormatCancel')?.addEventListener('click', () => {
      closeModal('#clearFormatModal');
    });
    $('#clearFormatConfirm')?.addEventListener('click', () => {
      executeClearFormatting();
    });

    // Change Case Popover (Positioned above editor, persists text selection)
    const changeCaseBtn = $('#changeCaseBtn');
    const casePopover = $('#casePopover');
    if (changeCaseBtn && casePopover) {
      changeCaseBtn.addEventListener('mousedown', () => saveSelection());
      changeCaseBtn.addEventListener('click', e => {
        e.stopPropagation();
        saveSelection();
        const wasOpen = casePopover.classList.contains('show');
        if (window.DocFlow?.UI?.closeAllPopovers) window.DocFlow.UI.closeAllPopovers();
        if (!wasOpen) {
          if (window.DocFlow?.UI?.positionPopover) {
            window.DocFlow.UI.positionPopover(changeCaseBtn, casePopover);
          } else {
            casePopover.classList.add('show');
          }
        } else {
          casePopover.classList.remove('show');
        }
      });
      $$('#casePopover .spacing-opt-item').forEach(item => {
        item.addEventListener('mousedown', e => e.preventDefault());
        item.addEventListener('click', e => {
          e.stopPropagation();
          changeTextCase(item.dataset.case);
          casePopover.classList.remove('show');
        });
      });
    }

    // Format Painter & Word Wrap & Column Break
    $('#formatPainterBtn')?.addEventListener('click', toggleFormatPainter);
    $('#formatPainterBtn')?.addEventListener('dblclick', resetFormatPainter);
    $('#wordWrapBtn')?.addEventListener('click', toggleWordWrap);
    $('#layoutColumnBreakBtn')?.addEventListener('click', insertColumnBreak);
    $('#popoverColumnBreakItem')?.addEventListener('click', () => {
      insertColumnBreak();
      $('#columnsPopover')?.classList.remove('show');
    });

    // Home Menu Sort Dropdown (Ascending / Descending) (Issue 4)
    const sortBtn = $('#homeExcelSortBtn');
    const sortPopover = $('#sortPopover');
    if (sortBtn && sortPopover) {
      sortBtn.addEventListener('mousedown', () => saveSelection());
      sortBtn.addEventListener('click', e => {
        e.stopPropagation();
        const wasOpen = sortPopover.classList.contains('show');
        if (window.DocFlow?.UI?.closeAllPopovers) window.DocFlow.UI.closeAllPopovers();
        if (!wasOpen) {
          if (window.DocFlow?.UI?.positionPopover) {
            window.DocFlow.UI.positionPopover(sortBtn, sortPopover);
          } else {
            sortPopover.classList.add('show');
          }
        }
      });

      $('#sortAscBtn')?.addEventListener('click', e => {
        e.stopPropagation();
        sortPopover.classList.remove('show');
        restoreSelection();
        sortSelectedTextOrTable('asc');
      });

      $('#sortDescBtn')?.addEventListener('click', e => {
        e.stopPropagation();
        sortPopover.classList.remove('show');
        restoreSelection();
        sortSelectedTextOrTable('desc');
      });
    }
    $('#homePptShadowBtn')?.addEventListener('click', toggleTextShadow);

    // Font Family Popover & Input Box Controls
    const fontFamilyBtn = $('#fontFamilyBtn');
    const fontFamilyInput = $('#fontFamilyInput');
    const fontFamilyPopover = $('#fontFamilyPopover');

    function applySelectedFont(fontVal, fontName) {
      if (!fontVal) return;
      saveSnapshot();
      window._activeExcelFontFamily = fontVal;
      if (fontFamilyInput) {
        fontFamilyInput.value = fontName || fontVal.replace(/['"]/g, '').split(',')[0].trim();
        fontFamilyInput.style.fontFamily = fontVal;
      }
      const fontLabel = $('#fontFamilyLabel');
      if (fontLabel) {
        fontLabel.textContent = fontName || fontVal;
        fontLabel.style.fontFamily = fontVal;
      }
      const excelContainer = document.querySelector('.excel-spreadsheet-container');
      if (excelContainer) {
        excelContainer.style.setProperty('--excel-default-font', fontVal);
        const gridTable = excelContainer.querySelector('.excel-grid-table');
        if (gridTable) gridTable.style.fontFamily = fontVal;
      }
      if (window._activeExcelCell && window._activeExcelCell.tagName === 'TD') {
        window._activeExcelCell.style.fontFamily = fontVal;
      }
      const excelCells = getSelectedExcelCells();
      if (excelCells.length > 0) {
        excelCells.forEach(c => { c.style.fontFamily = fontVal; });
        notifyChange();
        saveSnapshot();
        updateToolbarState();
      } else if (window.DocFlow.currentMode === 'edit') {
        restoreSelection();
        const sel = window.getSelection();
        if (sel && sel.isCollapsed && sel.rangeCount > 0) {
          let node = sel.getRangeAt(0).startContainer;
          if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;
          const block = node?.closest('p, div:not(.doc-flow):not(.page-body):not(.page), h1, h2, h3, h4, h5, h6, li, td, th');
          if (block && isNodeInActiveDoc(block)) {
            block.style.fontFamily = fontVal;
          } else {
            document.execCommand('fontName', false, fontVal);
          }
        } else {
          document.execCommand('fontName', false, fontVal);
        }
        notifyChange();
        saveSnapshot();
        updateToolbarState();
        if (isDocxActive()) window.DocEditor?.repaginate?.();
      }
      $$('#fontFamilyPopover .spacing-opt-item').forEach(el => {
        el.classList.toggle('active', el.dataset.font === fontVal || el.dataset.name?.toLowerCase() === (fontName || '').toLowerCase());
      });
      fontFamilyPopover?.classList.remove('show');
      showToast(`Font family set: ${fontName || fontVal}`, 'info');
      focusEditor();
    }

    if (fontFamilyBtn) {
      fontFamilyBtn.addEventListener('mousedown', e => {
        e.preventDefault();
        saveSelection();
      });
      fontFamilyBtn.addEventListener('click', e => {
        e.stopPropagation();
        saveSelection();
        if (fontFamilyPopover?.classList.contains('show')) {
          fontFamilyPopover.classList.remove('show');
        } else if (fontFamilyPopover) {
          window.DocFlow?.UI?.positionPopover?.(fontFamilyBtn, fontFamilyPopover);
        }
      });
    }

    if (fontFamilyInput) {
      fontFamilyInput.addEventListener('mousedown', () => saveSelection());
      fontFamilyInput.addEventListener('focus', () => {
        saveSelection();
        if (fontFamilyPopover && !fontFamilyPopover.classList.contains('show')) {
          window.DocFlow?.UI?.positionPopover?.(fontFamilyInput, fontFamilyPopover);
        }
      });
      fontFamilyInput.addEventListener('input', () => {
        const query = fontFamilyInput.value.trim().toLowerCase();
        if (fontFamilyPopover && !fontFamilyPopover.classList.contains('show')) {
          window.DocFlow?.UI?.positionPopover?.(fontFamilyInput, fontFamilyPopover);
        }
        const items = Array.from(fontFamilyPopover.querySelectorAll('.font-opt-item'));
        items.sort((a, b) => {
          const nameA = (a.dataset.name || '').toLowerCase();
          const nameB = (b.dataset.name || '').toLowerCase();
          const matchA = nameA.startsWith(query) ? 2 : (nameA.includes(query) ? 1 : 0);
          const matchB = nameB.startsWith(query) ? 2 : (nameB.includes(query) ? 1 : 0);
          if (matchA !== matchB) return matchB - matchA;
          return nameA.localeCompare(nameB);
        });
        items.forEach(item => {
          const name = (item.dataset.name || '').toLowerCase();
          const matches = !query || name.includes(query);
          item.style.display = matches ? 'flex' : 'none';
          fontFamilyPopover.appendChild(item);
        });
      });
      fontFamilyInput.addEventListener('keydown', e => {
        if (e.key === 'Enter') {
          e.preventDefault();
          const query = fontFamilyInput.value.trim();
          const matched = Array.from(fontFamilyPopover.querySelectorAll('.font-opt-item')).find(item => {
            const name = (item.dataset.name || '').toLowerCase();
            return name === query.toLowerCase() || name.startsWith(query.toLowerCase());
          });
          if (matched) {
            applySelectedFont(matched.dataset.font, matched.dataset.name);
          } else if (query) {
            applySelectedFont(`"${query}", sans-serif`, query);
          }
        }
      });
    }

    $$('#fontFamilyPopover .spacing-opt-item[data-font]').forEach(item => {
      item.addEventListener('mousedown', e => e.preventDefault());
      item.addEventListener('click', () => {
        applySelectedFont(item.dataset.font, item.dataset.name || item.textContent.trim());
      });
    });

    // Number Type Font Size Input & Stepper Buttons (No Limit)
    const fontSizeInput = $('#fontSizeInput');
    const fontSizeDec = $('#fontSizeDec');
    const fontSizeInc = $('#fontSizeInc');

    if (fontSizeInput) {
      fontSizeInput.addEventListener('mousedown', () => saveSelection());
      fontSizeInput.addEventListener('change', function () {
        setFontSize(this.value);
      });
      fontSizeInput.addEventListener('keydown', function (e) {
        if (e.key === 'Enter') {
          e.preventDefault();
          setFontSize(this.value);
        }
      });
    }

    if (fontSizeDec) {
      fontSizeDec.addEventListener('mousedown', e => e.preventDefault());
      fontSizeDec.addEventListener('click', () => {
        const cur = parseInt(fontSizeInput?.value, 10) || 15;
        setFontSize(Math.max(1, cur - 1));
      });
    }

    if (fontSizeInc) {
      fontSizeInc.addEventListener('mousedown', e => e.preventDefault());
      fontSizeInc.addEventListener('click', () => {
        const cur = parseInt(fontSizeInput?.value, 10) || 15;
        setFontSize(cur + 1);
      });
    }

    // Backward compatibility for old fontSize dropdown if present
    const oldFontSize = $('#fontSize');
    if (oldFontSize) {
      oldFontSize.addEventListener('focus', () => saveSelection());
      oldFontSize.addEventListener('mousedown', () => saveSelection());
      oldFontSize.addEventListener('change', function () {
        if (window.DocFlow.currentMode !== 'edit') return;
        restoreSelection();
        document.execCommand('fontSize', false, this.value);
        notifyChange();
        updateToolbarState();
      });
    }

    // Heading Select — saves selection on focus and mousedown, restores on change
    const headingSelect = $('#headingSelect');
    if (headingSelect) {
      headingSelect.addEventListener('focus', () => saveSelection());
      headingSelect.addEventListener('mousedown', () => saveSelection());
      headingSelect.addEventListener('change', function () {
        if (window.DocFlow.currentMode !== 'edit') return;
        restoreSelection();
        const val = this.value;
        document.execCommand('formatBlock', false, val === 'p' ? '<p>' : `<${val}>`);
        notifyChange();
        updateToolbarState();
        showToast(`Heading set to ${val === 'p' ? 'Normal Paragraph' : val.toUpperCase()}`, 'info');
        if (window.DocFlow.Find) window.DocFlow.Find.scheduleOutlineUpdate();
      });
    }

    // Bullets & Numbering Dropdown Popover
    const bulletDropdownBtn = $('#bulletDropdownBtn');
    const bulletPopover = $('#bulletPopover');
    if (bulletDropdownBtn && bulletPopover) {
      bulletDropdownBtn.addEventListener('mousedown', e => {
        saveSelection();
        e.preventDefault();
      });
      bulletDropdownBtn.addEventListener('click', e => {
        e.stopPropagation();
        saveSelection();
        const wasOpen = bulletPopover.classList.contains('show');
        if (window.DocFlow?.UI?.closeAllPopovers) window.DocFlow.UI.closeAllPopovers();
        if (!wasOpen) {
          if (window.DocFlow?.UI?.positionPopover) {
            window.DocFlow.UI.positionPopover(bulletDropdownBtn, bulletPopover);
          } else {
            bulletPopover.classList.add('show');
          }
        }
      });

      $$('.bullet-opt-card').forEach(card => {
        card.addEventListener('mousedown', e => {
          saveSelection();
          e.preventDefault();
        });
        card.addEventListener('click', () => {
          const listType = card.dataset.listType;
          restoreSelection();
          applyListStyle(listType);
          bulletPopover.classList.remove('show');
        });
      });
    }

    // Line Spacing Popover
    const lineSpacingBtn = $('#lineSpacingBtn');
    const spacingPopover = $('#spacingPopover');
    if (lineSpacingBtn && spacingPopover) {
      lineSpacingBtn.addEventListener('mousedown', e => {
        saveSelection();
        e.preventDefault();
      });
      lineSpacingBtn.addEventListener('click', e => {
        e.stopPropagation();
        saveSelection();
        const wasOpen = spacingPopover.classList.contains('show');
        if (window.DocFlow?.UI?.closeAllPopovers) window.DocFlow.UI.closeAllPopovers();
        if (!wasOpen) {
          if (window.DocFlow?.UI?.positionPopover) {
            window.DocFlow.UI.positionPopover(lineSpacingBtn, spacingPopover);
          } else {
            spacingPopover.classList.add('show');
          }
        }
      });

      $$('.spacing-opt-item').forEach(item => {
        item.addEventListener('click', () => {
          const val = item.dataset.spacing;
          restoreSelection();
          applyLineSpacing(val);
          spacingPopover.classList.remove('show');
        });
      });
    }

    // Close Popovers on Outside Click
    document.addEventListener('click', e => {
      if (!e.target.closest('.bullet-dropdown-wrap')) {
        bulletPopover?.classList.remove('show');
        spacingPopover?.classList.remove('show');
      }
    });

    // Clipboard Buttons (Cut, Copy, Paste)
    $('#btnCut')?.addEventListener('click', () => {
      focusEditor();
      try {
        document.execCommand('cut');
        showToast('Cut to clipboard', 'info');
      } catch (e) {
        showToast('Use Ctrl+X to cut', 'info');
      }
    });

    $('#btnCopy')?.addEventListener('click', () => {
      const selLine = window.DocFlow?.ImageManager?.getSelectedLine?.();
      const selImg = window.DocFlow?.ImageManager?.getSelectedImage?.();

      if (selLine) {
        const clone = selLine.cloneNode(true);
        clone.classList.remove('df-selected-line');
        const cleanHtml = clone.outerHTML;
        if (navigator.clipboard?.writeText) {
          navigator.clipboard.writeText(cleanHtml);
        }
        showToast(window.DocFlow.ImageManager?.isNoteElement?.(selLine) ? 'Note copied' : 'Line copied', 'info');
        return;
      }
      if (selImg) {
        const clone = selImg.cloneNode(true);
        clone.classList.remove('df-selected-image');
        clone.querySelectorAll?.('.df-img-toolbar, .df-resize-handle, .df-img-move-handle').forEach(h => h.remove());
        const cleanHtml = clone.outerHTML;
        if (navigator.clipboard?.writeText) {
          navigator.clipboard.writeText(cleanHtml);
        }
        showToast('Element copied to clipboard', 'info');
        return;
      }

      focusEditor();
      try {
        document.execCommand('copy');
        showToast('Copied to clipboard', 'info');
      } catch (e) {
        showToast('Use Ctrl+C to copy', 'info');
      }
    });

    $('#btnPaste')?.addEventListener('click', async () => {
      const fmt = getDocFormatKind();
      if (fmt === 'excel' || fmt === 'pptx' || fmt === 'pdf') {
        focusEditor();
        try {
          if (navigator.clipboard && navigator.clipboard.readText) {
            const text = await navigator.clipboard.readText();
            if (text) {
              insertHtmlAtCursor(escHtml(text).replace(/\n/g, '<br>'));
              return;
            }
          }
          document.execCommand('paste');
        } catch (e) {
          showToast('Use Ctrl+V to paste', 'info');
        }
        return;
      }

      if (fmt === 'docx') {
        window.DocEditor?.focus?.();
      } else {
        focusEditor();
      }

      try {
        if (navigator.clipboard) {
          let rawHtml = '';
          let rawPlain = '';
          if (navigator.clipboard.read) {
            try {
              const items = await navigator.clipboard.read();
              for (const item of items) {
                if (!rawHtml && item.types.includes('text/html')) {
                  rawHtml = await (await item.getType('text/html')).text();
                }
                if (!rawPlain && item.types.includes('text/plain')) {
                  rawPlain = await (await item.getType('text/plain')).text();
                }
              }
            } catch (err) { }
          }
          if (!rawPlain && navigator.clipboard.readText) {
            try { rawPlain = await navigator.clipboard.readText(); } catch (err) { }
          }

          if (rawHtml || rawPlain) {
            const sanitized = sanitizePastedHtml(rawHtml, rawPlain, { mode: fmt });
            if (sanitized.kind === 'text') {
              if (fmt === 'docx') {
                window.DocEditor?.pushUndo?.();
                document.execCommand('insertText', false, sanitized.content);
                window.DocEditor?.repaginate?.(true);
                notifyChange();
              } else {
                insertCleanTextAtCursor(sanitized.content);
              }
            } else if (sanitized.content) {
              insertHtmlAtCursor(sanitized.content);
              setTimeout(() => window.DocFlow.ImageManager?.refreshElementListeners?.(), 40);
            }
            showToast('Pasted clean content', 'success');
            return;
          }
        }
        document.execCommand('paste');
      } catch (e) {
        showToast('Use Ctrl+V to paste', 'info');
      }
    });

    // Additional Dialog Setups
    setupColorPickers();
    setupTableInsert();
    setupTableResizing();
    setupLinkInsert();
    setupHrAndQuote();
    setupClickAndType();
    setupTextDragAndDrop();

    // Text Drag and Drop across .html, .md, .txt, and .docx (single & multi-page)
    function setupTextDragAndDrop() {
      let activeTextDrag = null;
      let dropCaretEl = null;

      function hideDropCaret() {
        if (dropCaretEl && dropCaretEl.parentNode) {
          dropCaretEl.parentNode.removeChild(dropCaretEl);
        }
        dropCaretEl = null;
      }

      function showDropCaretAtRange(r) {
        if (!r) { hideDropCaret(); return; }
        let rect = r.getBoundingClientRect();
        if ((!rect || (rect.width === 0 && rect.height === 0)) && r.getClientRects) {
          const rects = r.getClientRects();
          if (rects && rects.length) rect = rects[0];
        }
        if (!rect || rect.height === 0) {
          const el = r.startContainer.nodeType === Node.ELEMENT_NODE ? r.startContainer : r.startContainer.parentElement;
          const elRect = el?.getBoundingClientRect?.();
          if (!elRect) { hideDropCaret(); return; }
          rect = { left: elRect.left + 2, top: elRect.top + 2, height: Math.min(20, Math.max(14, elRect.height || 18)) };
        }
        if (!dropCaretEl) {
          dropCaretEl = document.createElement('div');
          dropCaretEl.className = 'df-text-drop-caret';
          document.body.appendChild(dropCaretEl);
        }
        dropCaretEl.style.left = `${Math.round(rect.left)}px`;
        dropCaretEl.style.top = `${Math.round(rect.top)}px`;
        dropCaretEl.style.height = `${Math.max(14, Math.min(36, Math.round(rect.height || 18)))}px`;
      }

      function getCaretRangeAtCoords(x, y) {
        if (document.caretRangeFromPoint) {
          return document.caretRangeFromPoint(x, y);
        }
        if (document.caretPositionFromPoint) {
          const pos = document.caretPositionFromPoint(x, y);
          if (pos) {
            const r = document.createRange();
            r.setStart(pos.offsetNode, pos.offset);
            r.collapse(true);
            return r;
          }
        }
        return null;
      }

      function isBlockedWidgetOrControl(el) {
        if (!el || !el.closest) return true;
        return !!el.closest('.excel-spreadsheet-container, .excel-grid-table, .pptx-slide-card, .pptx-slide-wrapper, .pdf-page-wrapper, .df-img-toolbar, .df-resize-handle, .df-img-move-handle, .df-line-move-handle, .df-line-resize-handle, .df-line-plus-btn, .df-line-popover, .df-table-move-handle, .df-table-corner-handle, .doc-shape-container, .doc-chart-container, .doc-custom-note, .doc-interactive-note, .onenote-sticky-note, .hf-area, input, textarea, select, button');
      }

      function resolveEditableDropRoot(targetEl) {
        if (!targetEl) return null;
        const fmt = getDocFormatKind(targetEl);
        if (fmt === 'excel' || fmt === 'pptx' || fmt === 'pdf') return null;
        if (isBlockedWidgetOrControl(targetEl)) return null;

        if (fmt === 'docx' || targetEl.closest('#wordpageApp') || targetEl.closest('#workspace')) {
          const flow = targetEl.closest('.doc-flow') || targetEl.closest('.page')?.querySelector('.doc-flow');
          if (flow && flow.isContentEditable) return flow;
          return null;
        }
        const codePre = targetEl.closest('pre.html-code-view, pre.md-code-view') || editor?.querySelector('pre.html-code-view, pre.md-code-view');
        if (codePre && editor?.contains(targetEl)) return codePre;
        if (editor && (targetEl === editor || editor.contains(targetEl) || targetEl.closest('#editorWrap'))) {
          return editor;
        }
        return null;
      }

      function cloneRangeHtml(r) {
        const div = document.createElement('div');
        div.appendChild(r.cloneContents());
        return div.innerHTML;
      }

      function onTextDragStart(e) {
        if (document.body.classList.contains('reading-mode') || window.DocFlow?.currentMode !== 'edit') return;
        if (e.dataTransfer?.types?.includes('Files')) return;
        const t = e.target?.nodeType === Node.TEXT_NODE ? e.target.parentElement : e.target;
        if (!t || t.tagName === 'IMG' || window._movingImg || isBlockedWidgetOrControl(t)) return;
        const fmt = getDocFormatKind(t);
        if (fmt === 'excel' || fmt === 'pptx' || fmt === 'pdf') return;

        const sel = window.getSelection();
        if (!sel || !sel.rangeCount || sel.isCollapsed) return;
        const range = sel.getRangeAt(0);
        const anc = range.commonAncestorContainer.nodeType === Node.TEXT_NODE ? range.commonAncestorContainer.parentElement : range.commonAncestorContainer;
        const sourceRoot = resolveEditableDropRoot(anc || t);
        if (!sourceRoot) return;

        const text = sel.toString();
        if (!text) return;
        const html = (fmt === 'html-code' || fmt === 'md-code' || fmt === 'txt') ? '' : cloneRangeHtml(range);

        activeTextDrag = {
          range: range.cloneRange(),
          text,
          html,
          formatKind: fmt,
          sourceRoot
        };

        try {
          e.dataTransfer.effectAllowed = 'copyMove';
          e.dataTransfer.setData('text/plain', text);
          if (html) e.dataTransfer.setData('text/html', html);
        } catch (_) { }
      }

      function onTextDragOver(e) {
        if (document.body.classList.contains('reading-mode') || window.DocFlow?.currentMode !== 'edit') return;
        if (Array.from(e.dataTransfer?.types || []).includes('Files')) return;

        const targetEl = e.target?.nodeType === Node.TEXT_NODE ? e.target.parentElement : e.target;
        const dropRoot = resolveEditableDropRoot(targetEl);
        if (!dropRoot) { hideDropCaret(); return; }

        const hasTextPayload = !!activeTextDrag || Array.from(e.dataTransfer?.types || []).some(t => t === 'text/plain' || t === 'text/html');
        if (!hasTextPayload) return;

        e.preventDefault();
        e.stopPropagation();
        if (e.dataTransfer) {
          e.dataTransfer.dropEffect = (activeTextDrag && !e.ctrlKey) ? 'move' : 'copy';
        }
        const r = getCaretRangeAtCoords(e.clientX, e.clientY);
        if (r && dropRoot.contains(r.startContainer)) {
          showDropCaretAtRange(r);
        }
      }

      function onTextDrop(e) {
        hideDropCaret();
        if (document.body.classList.contains('reading-mode') || window.DocFlow?.currentMode !== 'edit') return;
        if (Array.from(e.dataTransfer?.types || []).includes('Files')) return;

        const targetEl = e.target?.nodeType === Node.TEXT_NODE ? e.target.parentElement : e.target;
        const dropRoot = resolveEditableDropRoot(targetEl);
        if (!dropRoot) { activeTextDrag = null; return; }

        const droppedPlain = activeTextDrag ? activeTextDrag.text : (e.dataTransfer?.getData('text/plain') || '');
        const droppedHtml = activeTextDrag ? activeTextDrag.html : (e.dataTransfer?.getData('text/html') || '');
        if (!droppedPlain && !droppedHtml) { activeTextDrag = null; return; }

        e.preventDefault();
        e.stopPropagation();

        const fmt = getDocFormatKind(dropRoot);
        let dropRange = getCaretRangeAtCoords(e.clientX, e.clientY);
        if (!dropRange || !dropRoot.contains(dropRange.startContainer)) {
          dropRange = document.createRange();
          const fallbackTarget = dropRoot.querySelector('p:last-child') || dropRoot;
          dropRange.selectNodeContents(fallbackTarget);
          dropRange.collapse(false);
        }

        const isCopy = !activeTextDrag || !!e.ctrlKey;

        // Avoid dropping a range strictly inside itself when moving
        if (!isCopy && activeTextDrag) {
          try {
            const cmpStart = activeTextDrag.range.compareBoundaryPoints(Range.START_TO_START, dropRange);
            const cmpEnd = activeTextDrag.range.compareBoundaryPoints(Range.END_TO_END, dropRange);
            if (cmpStart <= 0 && cmpEnd >= 0) {
              activeTextDrag = null;
              return;
            }
          } catch (_) { }
        }

        if (fmt === 'docx') {
          window.DocEditor?.pushUndo?.();
        } else {
          saveSnapshot();
        }

        // Pin target position so deleting source selection never shifts drop offsets
        const pin = document.createElement('span');
        pin.setAttribute('data-df-drop-pin', '1');
        try {
          dropRange.insertNode(pin);
        } catch (_) {
          dropRoot.appendChild(pin);
        }

        if (!isCopy && activeTextDrag) {
          try {
            activeTextDrag.range.deleteContents();
            const srcRoot = activeTextDrag.sourceRoot;
            if (srcRoot && srcRoot.classList?.contains('doc-flow')) {
              Array.from(srcRoot.querySelectorAll('p')).forEach(p => {
                if (!p.textContent.trim() && !p.querySelector('img, br, svg, table')) p.innerHTML = '<br>';
              });
              if (!srcRoot.children.length && !srcRoot.textContent.trim()) {
                srcRoot.innerHTML = '<p><br></p>';
              }
            }
          } catch (_) { }
        }

        const sanitized = sanitizePastedHtml(droppedHtml, droppedPlain, { mode: fmt, target: dropRoot });
        const afterRange = document.createRange();
        const sel = window.getSelection();

        if (sanitized.kind === 'text' || fmt === 'html-code' || fmt === 'md-code') {
          const textVal = sanitized.content || droppedPlain;
          const tn = document.createTextNode(textVal);
          pin.parentNode.insertBefore(tn, pin);
          pin.remove();
          dropRoot.normalize();
          try {
            afterRange.setStartAfter(tn);
            afterRange.setEndAfter(tn);
          } catch (_) {
            afterRange.selectNodeContents(dropRoot);
            afterRange.collapse(false);
          }
        } else {
          const frag = document.createRange().createContextualFragment(sanitized.content || escHtml(droppedPlain).replace(/\n/g, '<br>'));
          const lastInserted = frag.lastChild;
          // If dropping multi-block HTML inside an existing <p> in docx/rich mode cleanly split or replace pin
          pin.parentNode.insertBefore(frag, pin);
          pin.remove();
          if (lastInserted && lastInserted.isConnected) {
            afterRange.setStartAfter(lastInserted);
            afterRange.setEndAfter(lastInserted);
          } else {
            afterRange.selectNodeContents(dropRoot);
            afterRange.collapse(false);
          }
        }

        if (sel) {
          sel.removeAllRanges();
          sel.addRange(afterRange);
          savedSelection = afterRange.cloneRange();
        }

        activeTextDrag = null;
        if (fmt === 'docx') {
          window.DocEditor?.setActiveFlow?.(dropRoot);
          window.DocEditor?.repaginate?.(true);
        }
        notifyChange();
      }

      function onTextDragEnd() {
        hideDropCaret();
        activeTextDrag = null;
      }

      const wsEl = document.getElementById('workspace');
      const wrapEl = document.getElementById('editorWrap');
      [editor, wrapEl, wsEl].forEach(host => {
        if (!host) return;
        host.addEventListener('dragstart', onTextDragStart, true);
        host.addEventListener('dragover', onTextDragOver, true);
        host.addEventListener('drop', onTextDrop, true);
        host.addEventListener('dragend', onTextDragEnd, true);
      });
      document.addEventListener('dragend', onTextDragEnd, true);
    }

    // Click-and-Type Anywhere (Double-Click on Laptop / Double-Tap on Mobile)
    function setupClickAndType() {
      if (!editor) return;
      const wrap = $('#editorWrap') || editor.parentElement;

      function findVisualTarget(clientX, clientY, target, page, strictHitOnly = false) {
        const visualSelector = '.doc-shape-container, .doc-chart-container, .doc-table, table:not(.excel-grid-table), img, .onenote-sticky-note, .doc-interactive-note, .doc-custom-note, .doc-note-card, hr, .doc-line-separator';
        // 1. Direct target or parent
        let visual = (target && target.closest?.(visualSelector));
        if (visual && isNodeInActiveDoc(visual)) return visual;

        // 2. Element from point
        if (document.elementFromPoint) {
          const elAtPoint = document.elementFromPoint(clientX, clientY);
          visual = elAtPoint?.closest?.(visualSelector);
          if (visual && isNodeInActiveDoc(visual)) return visual;
        }

        if (strictHitOnly) return null;

        // 3. Active selected image / shape proximity (tighter bounds so open-space clicks aren't hijacked)
        const selectedImg = window.DocFlow.ImageManager?.getSelectedImage?.();
        if (selectedImg && isNodeInActiveDoc(selectedImg)) {
          const sRect = selectedImg.getBoundingClientRect();
          if (clientX >= sRect.left - 16 && clientX <= sRect.right + 80 && clientY >= sRect.top - 16 && clientY <= sRect.bottom + 16) {
            return selectedImg;
          }
        }

        // 4. Proximity check: Tapped close to the right of or just below a standalone visual element
        const container = page || getActiveDocRoot() || editor;
        const allVisuals = Array.from(container.querySelectorAll('.doc-shape-container, .doc-chart-container, .doc-table, table:not(.excel-grid-table), img, .onenote-sticky-note, .doc-interactive-note, .doc-custom-note, .doc-note-card'));
        for (let i = allVisuals.length - 1; i >= 0; i--) {
          const v = allVisuals[i];
          const r = v.getBoundingClientRect();
          const isToRight = (clientY >= r.top - 6 && clientY <= r.bottom + 6 && clientX >= r.right && clientX <= r.right + 90);
          const isJustBelow = (clientY >= r.bottom && clientY <= r.bottom + 24 && clientX >= r.left - 10 && clientX <= r.right + 40);
          if (isToRight || isJustBelow) {
            return v;
          }
        }
        return null;
      }

      const measureCanvas = document.createElement('canvas');
      const measureCtx = measureCanvas.getContext('2d');

      function measureFontSpaceWidth(el, ch = '\u00A0') {
        try {
          const cs = getComputedStyle(el || editor);
          if (measureCtx) {
            measureCtx.font = `${cs.fontStyle || 'normal'} ${cs.fontWeight || '400'} ${cs.fontSize || '16px'} ${cs.fontFamily || 'sans-serif'}`;
            const w = measureCtx.measureText(ch.repeat(8)).width / 8;
            if (w > 1) return w;
          }
        } catch (_) {}
        return ch === ' ' ? 8.4 : 5;
      }

      function getRangeVisualRect(r) {
        if (!r) return null;
        try {
          const rects = r.getClientRects?.();
          if (rects && rects.length > 0 && (rects[0].width > 0 || rects[0].height > 0)) {
            return rects[rects.length - 1];
          }
          const rect = r.getBoundingClientRect();
          if (rect && (rect.height > 0 || rect.left > 0 || rect.top > 0)) return rect;
        } catch (_) {}
        return null;
      }

      function caretFromCoords(clientX, clientY) {
        let range = null;
        if (document.caretRangeFromPoint) {
          range = document.caretRangeFromPoint(clientX, clientY);
        } else if (document.caretPositionFromPoint) {
          const pos = document.caretPositionFromPoint(clientX, clientY);
          if (pos) {
            range = document.createRange();
            range.setStart(pos.offsetNode, pos.offset);
            range.collapse(true);
          }
        }
        return range;
      }

      function fillSpacesInEmptyBlock(blockEl, targetIndentPx, spaceW) {
        const count = Math.max(1, Math.min(200, Math.round(targetIndentPx / Math.max(3, spaceW))));
        const textNode = document.createTextNode('\u00A0'.repeat(count));
        blockEl.innerHTML = '';
        blockEl.appendChild(textNode);
        return { node: textNode, offset: count };
      }

      function padHorizontalAtCaret(range, clientX, rightLimit, refEl, pageContainer) {
        if (!range) return range;
        const containerEl = range.startContainer.nodeType === Node.TEXT_NODE ? range.startContainer.parentElement : range.startContainer;
        const block = containerEl?.closest?.('p, div, h1, h2, h3, h4, h5, h6, li, blockquote');
        const spaceW = measureFontSpaceWidth(block || refEl, '\u00A0');
        const clampedX = Math.min(rightLimit, clientX);

        // Determine if hit block is an empty line (<p><br></p>)
        if (block && block !== pageContainer && pageContainer.contains(block)) {
          const rawText = (block.textContent || '').replace(/\u200B/g, '');
          if (rawText.replace(/\u00A0/g, '').trim() === '' && !block.querySelector('img, svg, table')) {
            const bRect = block.getBoundingClientRect();
            const bCs = getComputedStyle(block);
            const contentLeft = bRect.left + (parseFloat(bCs.paddingLeft) || 0);
            const curSpaces = (rawText.match(/\u00A0/g) || []).length;
            const curEndX = contentLeft + curSpaces * spaceW;
            if (clampedX > curEndX + spaceW * 1.2) {
              const targetIndent = Math.max(0, clampedX - contentLeft);
              const { node, offset } = fillSpacesInEmptyBlock(block, targetIndent, spaceW);
              const nr = document.createRange();
              nr.setStart(node, offset);
              nr.collapse(true);
              return nr;
            }
          }
        }

        // Check non-empty line horizontal distance from caret end
        let curRect = getRangeVisualRect(range);
        if (!curRect && block) curRect = block.getBoundingClientRect();
        if (!curRect) return range;
        const curX = curRect.right || curRect.left;
        const extraPx = clampedX - curX;
        if (extraPx > Math.max(10, spaceW * 1.6)) {
          const spacesCount = Math.max(1, Math.min(180, Math.round(extraPx / spaceW)));
          const spaceStr = '\u00A0'.repeat(spacesCount);
          const sc = range.startContainer;
          if (sc.nodeType === Node.TEXT_NODE) {
            const off = range.startOffset;
            const val = sc.nodeValue || '';
            sc.nodeValue = val.slice(0, off) + spaceStr + val.slice(off);
            const nr = document.createRange();
            nr.setStart(sc, off + spacesCount);
            nr.collapse(true);
            return nr;
          } else {
            const textNode = document.createTextNode(spaceStr);
            try {
              range.insertNode(textNode);
              const nr = document.createRange();
              nr.setStart(textNode, spacesCount);
              nr.collapse(true);
              return nr;
            } catch (_) {}
          }
        }
        return range;
      }

      function performClickAndType(clientX, clientY, target, isTouchEvent = false) {
        if (window.DocFlow.currentMode !== 'edit') return;
        if (document.body.classList.contains('reading-mode')) return;

        // Do not trigger in Excel, PDF, or on UI controls / handles
        if (window.DocFlow?.isExcelExtensionDoc?.() || document.querySelector('.excel-spreadsheet-container') || (target && target.closest('.excel-spreadsheet-container, .excel-grid-table'))) return;
        if (window.DocFlow?.isPdfExtensionDoc?.()) return;
        if (target && target.closest('.quick-tools, .context-menu, .pptx-slide-sidebar, .tab-bar, .ribbon-container, .df-img-toolbar, .df-resize-handle, .df-img-move-handle, .df-line-move-handle, .df-line-resize-handle, .df-table-move-handle')) return;

        // 1. PowerPoint Presentation Slides (PPTX / PPT)
        const slideCard = (target && target.closest('.pptx-slide-card')) || editor.querySelector('.pptx-slide-wrapper.active-slide .pptx-slide-card') || editor.querySelector('.pptx-slide-card');
        if (slideCard && (document.body.classList.contains('slide-deck-mode') || window.DocFlow?.isPptxDocument?.())) {
          // Only match a direct visual element hit on slide (never hijack blank canvas beside images/shapes)
          const visualOnSlide = findVisualTarget(clientX, clientY, target, slideCard, true);
          if (visualOnSlide && !visualOnSlide.closest('.slide-quick-action-bar')) {
            if (visualOnSlide.classList.contains('doc-table') || visualOnSlide.tagName === 'TABLE') {
              const td = target?.closest?.('td, th') || visualOnSlide.querySelector('td, th');
              if (td) {
                const range = caretFromCoords(clientX, clientY) || document.createRange();
                if (!range.startContainer || !td.contains(range.startContainer)) {
                  range.selectNodeContents(td);
                  range.collapse(false);
                }
                const sel = window.getSelection();
                sel?.removeAllRanges();
                sel?.addRange(range);
                if (sel && sel.rangeCount) savedSelection = sel.getRangeAt(0).cloneRange();
                focusEditor(true);
              }
            }
            return;
          }

          // Remove stale empty borderless click-type slots before placing new caret
          Array.from(slideCard.querySelectorAll('.ppt-free-text')).forEach(ft => {
            if ((!target || !ft.contains(target)) && (ft.textContent || '').replace(/[\u00A0\u200B\s]/g, '') === '' && !ft.querySelector('img, svg, table')) {
              ft.remove();
            }
          });

          // Double/single-clicking inside an existing editable element or paragraph focuses at clicked line & column
          const editableTarget = target && !target.classList?.contains('slide-placeholder-text') && target.closest(
            '.slide-nested-card, .slide-freeform-rect, .slide-title-box, .slide-content-box, .pptx-slide-title, .pptx-slide-body, .ppt-free-text, p.ppt-flow-line'
          );

          if (editableTarget && editableTarget !== slideCard && !editableTarget.closest('.slide-quick-action-bar')) {
            editableTarget.contentEditable = 'true';
            try { editableTarget.focus({ preventScroll: true }); } catch (_) { try { editableTarget.focus(); } catch (__) {} }

            const sel = window.getSelection();
            if (sel) {
              const eRect = editableTarget.getBoundingClientRect();
              let range = caretFromCoords(clientX, clientY);
              if (!range || !editableTarget.contains(range.commonAncestorContainer)) {
                range = document.createRange();
                range.selectNodeContents(editableTarget);
                range.collapse(false);
              }
              range = padHorizontalAtCaret(range, clientX, eRect.right - 10, editableTarget, editableTarget);
              sel.removeAllRanges();
              sel.addRange(range);
              savedSelection = range.cloneRange();
            }
            focusEditor(true);
            notifyChange();
            return;
          }

          // Clicked on slide canvas: place borderless typing caret at clicked (row, col) WITHOUT showing any text box!
          slideCard.querySelector('.slide-placeholder-text')?.remove();
          const sRect = slideCard.getBoundingClientRect();
          const csCard = getComputedStyle(slideCard);
          const padLeft = parseFloat(csCard.paddingLeft) || 36;
          const padRight = parseFloat(csCard.paddingRight) || 36;
          const padTop = parseFloat(csCard.paddingTop) || 36;
          const flowChildren = Array.from(slideCard.children).filter(c =>
            getComputedStyle(c).position !== 'absolute' &&
            !c.classList.contains('slide-placeholder-text') &&
            !c.classList.contains('slide-overflow-warning')
          );
          const isCenteredOrRight = csCard.justifyContent === 'center' || csCard.justifyContent === 'flex-end' || csCard.textAlign === 'center';
          const hasFixedBoxOrGrid = !!slideCard.querySelector('[style*="display:grid"], [style*="display: grid"], .slide-nested-card, .slide-freeform-rect, .slide-title-box, .slide-content-box');
          const lastFlowRect = flowChildren.length ? flowChildren[flowChildren.length - 1].getBoundingClientRect() : null;
          const isBelowFlow = !lastFlowRect || clientY >= lastFlowRect.bottom - 2;

          saveSnapshot(true);
          const keptWrapTop = wrap ? wrap.scrollTop : null;

          if (!isCenteredOrRight && !hasFixedBoxOrGrid && isBelowFlow) {
            const fsCard = parseFloat(csCard.fontSize) || 16;
            const lhRaw = parseFloat(csCard.lineHeight);
            const stepPx = Number.isFinite(lhRaw) ? Math.max(18, Math.min(32, lhRaw)) : Math.max(20, Math.round(fsCard * 1.4));
            const spaceW = measureFontSpaceWidth(slideCard, '\u00A0');
            const fromY = lastFlowRect ? lastFlowRect.bottom : (sRect.top + padTop);
            const clampedY = Math.min(clientY, sRect.bottom - padTop - stepPx);
            const gapY = Math.max(0, clampedY - fromY);
            const maxLines = Math.max(1, Math.floor(Math.max(stepPx, sRect.bottom - padTop - fromY) / stepPx));
            const linesCount = Math.max(1, Math.min(maxLines, Math.floor(gapY / stepPx) + 1));

            for (let i = 0; i < linesCount - 1; i++) {
              const emptyP = document.createElement('p');
              emptyP.className = 'ppt-flow-line';
              emptyP.innerHTML = '<br>';
              slideCard.appendChild(emptyP);
            }

            const targetP = document.createElement('p');
            targetP.className = 'ppt-flow-line';
            const rawIndent = clientX - (sRect.left + padLeft);
            const maxIndent = Math.max(0, sRect.width - padLeft - padRight - 20);
            const indent = Math.max(0, Math.min(Math.round(maxIndent), Math.round(rawIndent)));
            let spaces = 0;
            if (indent > 14) {
              const info = fillSpacesInEmptyBlock(targetP, indent, spaceW);
              spaces = info.offset;
            } else {
              targetP.innerHTML = '<br>';
            }
            slideCard.appendChild(targetP);

            const r = document.createRange();
            if (spaces > 0 && targetP.firstChild && targetP.firstChild.nodeType === Node.TEXT_NODE) {
              r.setStart(targetP.firstChild, Math.min(spaces, targetP.firstChild.nodeValue.length));
            } else {
              r.setStart(targetP, 0);
            }
            r.collapse(true);
            const sel = window.getSelection();
            if (sel) {
              sel.removeAllRanges();
              sel.addRange(r);
              savedSelection = r.cloneRange();
            }
            try { slideCard.focus({ preventScroll: true }); } catch (_) { slideCard.focus(); }
            if (wrap && keptWrapTop !== null) wrap.scrollTop = keptWrapTop;
            focusEditor(true);
            notifyChange();
            saveSnapshot(true);
            return;
          }

          // Complex layout / beside existing boxes: create completely borderless, invisible text slot right at click coordinates
          const clickX = Math.max(16, Math.min(Math.max(16, sRect.width - 140), Math.round(clientX - sRect.left)));
          const clickY = Math.max(16, Math.min(Math.max(16, sRect.height - 36), Math.round(clientY - sRect.top)));
          const maxBoxW = Math.max(120, Math.round(sRect.width - clickX - 16));

          let maxZ = 15;
          slideCard.querySelectorAll('[style*="z-index"]').forEach(el => {
            const z = parseInt(el.style.zIndex, 10);
            if (!isNaN(z) && z >= maxZ) maxZ = z + 1;
          });

          const freeSlot = document.createElement('div');
          freeSlot.className = 'ppt-free-text';
          freeSlot.contentEditable = 'true';
          freeSlot.dataset.wrap = 'slide-free';
          freeSlot.style.cssText = `position:absolute;left:${clickX}px;top:${clickY}px;min-width:12px;max-width:${maxBoxW}px;min-height:24px;margin:0;padding:0;border:0;outline:0;background:transparent;box-shadow:none;font-size:18px;color:var(--text-primary);z-index:${Math.min(90, maxZ)};box-sizing:border-box;text-align:left;`;
          freeSlot.innerHTML = '<p style="margin:0;"><br></p>';
          slideCard.appendChild(freeSlot);

          const p = freeSlot.querySelector('p') || freeSlot;
          const range = document.createRange();
          range.setStart(p, 0);
          range.collapse(true);
          const sel = window.getSelection();
          if (sel) {
            sel.removeAllRanges();
            sel.addRange(range);
            savedSelection = range.cloneRange();
          }
          try { freeSlot.focus({ preventScroll: true }); } catch (_) { freeSlot.focus(); }
          if (wrap && keptWrapTop !== null) wrap.scrollTop = keptWrapTop;
          focusEditor(true);
          notifyChange();
          saveSnapshot(true);
          return;
        }

        // 2. Flow Documents: DOCX, MD, HTML, TXT
        const clickedDocxPage = isDocxActive() ? (target && target.closest('.page')) : null;
        const page = (target && target.closest('.doc-flow, .page-sheet, .editor-page')) ||
          (clickedDocxPage && clickedDocxPage.querySelector('.doc-flow')) ||
          getActiveDocRoot() || editor;
        if (isDocxActive() && page.classList?.contains('doc-flow')) {
          window.DocEditor?.setActiveFlow?.(page);
        }

        const scrollWrap = isDocxActive() ? getDocxWorkspace() : wrap;
        const keptScrollTop = scrollWrap ? scrollWrap.scrollTop : null;
        const preserveScroll = () => {
          if (scrollWrap && keptScrollTop !== null) {
            scrollWrap.scrollTop = keptScrollTop;
          }
        };

        const focusFlowAtRange = (range) => {
          const s = window.getSelection();
          if (s && range) {
            s.removeAllRanges();
            s.addRange(range);
            savedSelection = range.cloneRange();
          }
          if (isDocxActive() && page.classList?.contains('doc-flow')) {
            window.DocEditor?.setActiveFlow?.(page);
            window.DocEditor?.focus?.(page);
          } else {
            try { editor.focus({ preventScroll: true }); } catch (_) { editor.focus(); }
            focusEditor(true);
          }
          preserveScroll();
        };

        const focusFlowNoJump = (pNode, spaceCount = 0) => {
          const targetNode = pNode && pNode.isConnected ? pNode : ((isDocxActive() ? window.DocEditor?.getActiveFlow?.() : page)?.lastElementChild || page);
          const r = document.createRange();
          if (spaceCount > 0 && targetNode.firstChild && targetNode.firstChild.nodeType === Node.TEXT_NODE) {
            r.setStart(targetNode.firstChild, Math.min(spaceCount, targetNode.firstChild.nodeValue.length));
          } else {
            r.setStart(targetNode, 0);
          }
          r.collapse(true);
          focusFlowAtRange(r);
        };

        // 2A. Code / Plaintext <pre> view (HTML & Markdown editors)
        const preEl = (!isDocxActive()) && ((target && target.closest('pre.html-code-view, pre.md-code-view')) || page.querySelector('pre.html-code-view, pre.md-code-view'));
        if (preEl) {
          saveSnapshot(true);
          const preRect = preEl.getBoundingClientRect();
          const csPre = getComputedStyle(preEl);
          const prePadL = parseFloat(csPre.paddingLeft) || 0;
          const prePadT = parseFloat(csPre.paddingTop) || 0;
          const prePadR = parseFloat(csPre.paddingRight) || 0;
          const fsPre = parseFloat(csPre.fontSize) || 14;
          const lhPreRaw = parseFloat(csPre.lineHeight);
          const lhPre = Number.isFinite(lhPreRaw) ? Math.max(14, lhPreRaw) : Math.max(16, Math.round(fsPre * 1.55));
          const charW = measureFontSpaceWidth(preEl, 'M') || 8.4;

          const contentTop = preRect.top + prePadT;
          const contentLeft = preRect.left + prePadL;
          const maxPreWidthCols = Math.max(20, Math.floor((preRect.width - prePadL - prePadR - 12) / charW));

          const rawTxt = (preEl.textContent || '').replace(/\r\n/g, '\n');
          const lines = rawTxt === '' ? [''] : rawTxt.split('\n');
          const targetRow = Math.max(0, Math.min(300, Math.floor(Math.max(0, clientY - contentTop) / lhPre)));
          const clickedCol = Math.max(0, Math.min(maxPreWidthCols, Math.round(Math.max(0, clientX - contentLeft) / charW)));

          // Check if clicking within existing non-empty line text -> use exact caretRangeFromPoint when before line end
          if (targetRow < lines.length && lines[targetRow].length > 0 && clickedCol <= lines[targetRow].length) {
            const directPreRange = caretFromCoords(clientX, clientY);
            if (directPreRange && preEl.contains(directPreRange.startContainer)) {
              const rRect = getRangeVisualRect(directPreRange);
              if (rRect && clientX <= rRect.right + charW * 1.1) {
                focusFlowAtRange(directPreRange);
                return;
              }
            }
          }

          let changed = false;
          while (lines.length <= targetRow) {
            lines.push('');
            changed = true;
          }
          if (clickedCol > lines[targetRow].length) {
            lines[targetRow] += ' '.repeat(clickedCol - lines[targetRow].length);
            changed = true;
          }

          const finalCol = Math.min(clickedCol, lines[targetRow].length);
          let flatOffset = finalCol;
          for (let i = 0; i < targetRow; i++) {
            flatOffset += lines[i].length + 1;
          }

          if (changed) {
            preEl.textContent = lines.join('\n');
          } else if (!preEl.firstChild) {
            preEl.appendChild(document.createTextNode(''));
          }

          // Map flatOffset into preEl text node(s)
          const walker = document.createTreeWalker(preEl, NodeFilter.SHOW_TEXT, null);
          let remaining = flatOffset;
          let targetNode = null;
          let targetNodeOffset = 0;
          let tNode = walker.nextNode();
          while (tNode) {
            const len = tNode.nodeValue.length;
            if (remaining <= len) {
              targetNode = tNode;
              targetNodeOffset = remaining;
              break;
            }
            remaining -= len;
            tNode = walker.nextNode();
          }
          if (!targetNode) {
            targetNode = document.createTextNode('');
            preEl.appendChild(targetNode);
            targetNodeOffset = 0;
          }
          const r = document.createRange();
          r.setStart(targetNode, targetNodeOffset);
          r.collapse(true);
          focusFlowAtRange(r);
          if (changed) {
            notifyChange();
            saveSnapshot(true);
          }
          return;
        }

        const pageBody = page.closest?.('.page-body');
        const pRect = page.getBoundingClientRect();
        const bodyRect = pageBody ? pageBody.getBoundingClientRect() : pRect;
        const csPage = getComputedStyle(page);
        const rawPadLeft = parseFloat(csPage.paddingLeft);
        const rawPadRight = parseFloat(csPage.paddingRight);
        const rawPadTop = parseFloat(csPage.paddingTop);
        const padLeft = page.classList?.contains('doc-flow')
          ? (Number.isFinite(rawPadLeft) ? rawPadLeft : 0)
          : (rawPadLeft || 24);
        const padRight = page.classList?.contains('doc-flow')
          ? (Number.isFinite(rawPadRight) ? rawPadRight : 0)
          : (rawPadRight || 24);
        const padTop = page.classList?.contains('doc-flow')
          ? (Number.isFinite(rawPadTop) ? rawPadTop : 0)
          : (rawPadTop || 24);
        const rightLimit = pRect.right - padRight - 14;
        const rawIndent = clientX - pRect.left - padLeft;
        const maxIndent = isMobileView() ? Math.max(0, pRect.width - padLeft - padRight - 40) : Math.max(0, pRect.width - padLeft - padRight - 24);
        const indent = Math.max(0, Math.min(Math.round(maxIndent), Math.round(rawIndent)));
        const flowSpaceW = measureFontSpaceWidth(page, '\u00A0');

        // Feature: Write After Any Shape, Image, Chart, Table, or Visual Element (when clicked on/right next to it)
        const visualTarget = findVisualTarget(clientX, clientY, target, page);
        if (visualTarget && isNodeInActiveDoc(visualTarget)) {
          writeAfterElement(visualTarget);
          preserveScroll();
          return;
        }

        // All direct block elements in the page
        const blocks = Array.from(page.querySelectorAll(':scope > p, :scope > div:not(.doc-page-break):not(.page-header):not(.page-footer), :scope > h1, :scope > h2, :scope > h3, :scope > h4, :scope > h5, :scope > h6, :scope > ul, :scope > ol, :scope > table, :scope > blockquote, :scope > section, :scope > pre, :scope > img, :scope > .doc-shape-container, :scope > .doc-chart-container'));

        const measureStepPx = () => {
          const sample = blocks[blocks.length - 1] || page.querySelector('p, div, pre');
          if (sample) {
            const sr = sample.getBoundingClientRect();
            const scs = getComputedStyle(sample);
            const mb = parseFloat(scs.marginBottom) || 0;
            if (sr.height > 8) return Math.max(16, Math.min(34, sr.height + mb));
          }
          const lh = parseFloat(csPage.lineHeight);
          const fs = parseFloat(csPage.fontSize) || 16;
          return Number.isFinite(lh) ? Math.max(16, Math.min(34, lh + 4)) : Math.max(18, Math.round(fs * 1.4));
        };
        const stepPx = measureStepPx();

        const createPositionedLineP = () => {
          const p = document.createElement('p');
          let spacesCount = 0;
          if (indent > 14) {
            const info = fillSpacesInEmptyBlock(p, indent, flowSpaceW);
            spacesCount = info.offset;
          } else {
            p.innerHTML = '<br>';
          }
          return { p, spacesCount };
        };

        // Feature: Write anywhere on EMPTY page (DOCX, TXT, HTML, MD)
        const hasAnyVisuals = !!page.querySelector('img, .doc-shape-container, .doc-chart-container, table');
        const hasLooseInlineContent = blocks.length === 0 && !!(page.textContent.replace(/\u200B/g, '').trim() || page.querySelector('br'));
        const isEmptyPage = (blocks.length === 0 && !hasLooseInlineContent) || (page.textContent.trim() === '' && !hasAnyVisuals && !hasLooseInlineContent);

        if (isEmptyPage) {
          saveSnapshot(true);
          const preservedPageStart = page.dataset ? page.dataset.pageStart : undefined;
          if (page.classList?.contains('doc-flow') || page === editor) {
            page.innerHTML = '';
          } else {
            blocks.forEach(b => b.remove());
          }
          if (preservedPageStart !== undefined && page.dataset) {
            page.dataset.pageStart = preservedPageStart;
          }
          const fromY = pRect.top + padTop;
          const clampedY = pageBody ? Math.min(clientY, bodyRect.bottom - stepPx) : clientY;
          const gap = Math.max(0, clampedY - fromY);
          const maxAvailLines = pageBody ? Math.max(1, Math.floor(Math.max(stepPx, bodyRect.bottom - fromY - 6) / stepPx)) : 45;
          const linesCount = Math.max(1, Math.min(maxAvailLines, Math.floor(gap / stepPx) + 1));

          for (let i = 0; i < linesCount - 1; i++) {
            const emptyP = document.createElement('p');
            emptyP.innerHTML = '<br>';
            page.appendChild(emptyP);
          }

          const { p: targetP, spacesCount } = createPositionedLineP();
          page.appendChild(targetP);

          if (isDocxActive()) {
            window.DocEditor?.repaginate?.();
            preserveScroll();
          }
          focusFlowNoJump(targetP, spacesCount);
          notifyChange();
          saveSnapshot(true);
          return;
        }

        // Determine bottom-most existing content rect (handles both structured blocks & loose <br>/text nodes in TXT)
        let isBelowLastBlock = false;
        let lastRect = null;
        if (blocks.length > 0) {
          lastRect = blocks[blocks.length - 1].getBoundingClientRect();
          if (clientY > lastRect.bottom + 4) {
            isBelowLastBlock = true;
          }
        } else if (hasLooseInlineContent) {
          try {
            const cRange = document.createRange();
            cRange.selectNodeContents(page);
            const rects = cRange.getClientRects();
            if (rects.length > 0) {
              lastRect = rects[rects.length - 1];
              if (clientY > lastRect.bottom + 4) {
                isBelowLastBlock = true;
              }
            }
          } catch (_) {}
        }

        if (isBelowLastBlock) {
          saveSnapshot(true);
          const fromY = lastRect ? lastRect.bottom : pRect.top + padTop;
          const clampedY = pageBody ? Math.min(clientY, bodyRect.bottom - stepPx) : clientY;
          const gap = Math.max(0, clampedY - fromY);
          const maxAvailLines = pageBody ? Math.max(1, Math.floor(Math.max(stepPx, bodyRect.bottom - fromY - 6) / stepPx)) : 45;
          const linesCount = Math.max(1, Math.min(maxAvailLines, Math.floor(gap / stepPx) + 1));

          for (let i = 0; i < linesCount - 1; i++) {
            const emptyP = document.createElement('p');
            emptyP.innerHTML = '<br>';
            page.appendChild(emptyP);
          }

          const { p: targetP, spacesCount } = createPositionedLineP();
          page.appendChild(targetP);

          if (isDocxActive()) {
            window.DocEditor?.repaginate?.();
            preserveScroll();
          }
          focusFlowNoJump(targetP, spacesCount);
          notifyChange();
          saveSnapshot(true);
          return;
        }

        // Check if click landed in a clear vertical blank gap strictly between two blocks
        for (let i = 0; i < blocks.length - 1; i++) {
          const rPrev = blocks[i].getBoundingClientRect();
          const rNext = blocks[i + 1].getBoundingClientRect();
          const verticalGap = rNext.top - rPrev.bottom;
          if (verticalGap >= stepPx * 0.7 && clientY > rPrev.bottom + stepPx * 0.35 && clientY < rNext.top - 4) {
            saveSnapshot(true);
            const linesBetween = Math.max(1, Math.min(12, Math.floor((clientY - rPrev.bottom) / stepPx)));
            let anchor = blocks[i];
            for (let k = 0; k < linesBetween - 1; k++) {
              const spacerP = document.createElement('p');
              spacerP.innerHTML = '<br>';
              anchor.insertAdjacentElement('afterend', spacerP);
              anchor = spacerP;
            }
            const { p: gapP, spacesCount } = createPositionedLineP();
            anchor.insertAdjacentElement('afterend', gapP);
            if (isDocxActive()) {
              window.DocEditor?.repaginate?.();
              preserveScroll();
            }
            focusFlowNoJump(gapP, spacesCount);
            notifyChange();
            saveSnapshot(true);
            return;
          }
        }

        // Place caret at exact clicked line & horizontal column via caretRangeFromPoint + column padding
        let directRange = caretFromCoords(clientX, clientY);
        if (directRange && page.contains(directRange.commonAncestorContainer)) {
          const adjustedRange = padHorizontalAtCaret(directRange, clientX, rightLimit, page, page);
          focusFlowAtRange(adjustedRange);
          if (adjustedRange !== directRange) {
            notifyChange();
          }
          return;
        }

        // Fallback: create paragraph at end of page
        saveSnapshot(true);
        const { p: fallbackP, spacesCount: fbSpaces } = createPositionedLineP();
        page.appendChild(fallbackP);
        if (isDocxActive()) {
          window.DocEditor?.repaginate?.();
          preserveScroll();
        }
        focusFlowNoJump(fallbackP, fbSpaces);
        notifyChange();
        saveSnapshot(true);
      }

      let lastTouchDblTapAt = 0;

      // Laptop / Mouse Double-Click listener (ONLY double-click activates Click-Anywhere-to-Write)
      const onDblClick = (e) => {
        if (Date.now() - lastTouchDblTapAt < 500) {
          e.preventDefault();
          return;
        }
        if (document.body.classList.contains('reading-mode') || window.DocFlow.currentMode !== 'edit') return;
        if (window.DocFlow?.isExcelExtensionDoc?.() || window.DocFlow?.isPdfExtensionDoc?.()) return;
        if (e.target && e.target.closest('.excel-spreadsheet-container, .excel-grid-table, .quick-tools, .ribbon-container, .topbar, .tab-bar, .hf-area')) return;
        e.preventDefault();
        performClickAndType(e.clientX, e.clientY, e.target, false);
      };
      if (wrap) wrap.addEventListener('dblclick', onDblClick);
      else editor.addEventListener('dblclick', onDblClick);

      // Single-click ONLY places cursor at clicked spot without activating Click-Anywhere-to-Write (r.txt Req 1)
      const wrapClickHost = wrap || editor;
      if (wrapClickHost && !wrapClickHost._dfFlowSingleClickBound) {
        wrapClickHost._dfFlowSingleClickBound = true;
        let flowPtrDownX = 0, flowPtrDownY = 0;
        wrapClickHost.addEventListener('pointerdown', e => {
          flowPtrDownX = e.clientX;
          flowPtrDownY = e.clientY;
        });
        wrapClickHost.addEventListener('click', e => {
          if (e.detail >= 2) return;
          if (isDocxActive() || document.body.classList.contains('reading-mode') || window.DocFlow.currentMode !== 'edit') return;
          if (window.DocFlow?.isExcelExtensionDoc?.() || window.DocFlow?.isPdfExtensionDoc?.()) return;
          if (document.querySelector('.excel-spreadsheet-container')) return;
          if (Date.now() - lastTouchDblTapAt < 500) return;
          if (Math.hypot(e.clientX - flowPtrDownX, e.clientY - flowPtrDownY) > 6) return;
          const sel = window.getSelection();
          if (sel && !sel.isCollapsed) return;
          const target = e.target;
          if (!target || target.closest('a, button, input, select, textarea, .quick-tools, .ribbon-container, .topbar, .tab-bar, .hf-area, .df-img-toolbar, .df-resize-handle, .df-img-move-handle, .df-line-plus-btn, .df-line-popover, .df-table-corner-handle, .doc-note-close-btn, .doc-shape-text-editor, .doc-shape-container, .doc-chart-container, .doc-note-card, .onenote-sticky-note, .slide-quick-action-bar, .pptx-slide-sidebar, img, table')) return;

          // If single-clicked inside padding around <pre>/editor without browser landing a caret in it, point caret cleanly without creating spacers/spaces
          const page = target.closest('.page-sheet, .editor-page') || getActiveDocRoot() || editor;
          if (!page || document.querySelector('.pptx-slide-card')) return;
          if (!page.contains(target) && target !== wrapClickHost) return;

          const keptTop = wrap ? wrap.scrollTop : null;
          const hitRange = caretFromCoords(e.clientX, e.clientY);
          if (hitRange && page.contains(hitRange.startContainer)) {
            if (sel) {
              sel.removeAllRanges();
              sel.addRange(hitRange);
              savedSelection = hitRange.cloneRange();
            }
          }
          if (wrap && keptTop !== null) wrap.scrollTop = keptTop;
        });
      }
      const docxWsClickType = getDocxWorkspace();
      if (docxWsClickType && !docxWsClickType._dfDblClickBound) {
        docxWsClickType._dfDblClickBound = true;
        docxWsClickType.addEventListener('dblclick', e => { if (isDocxActive()) onDblClick(e); });

        // DOCX Single-click ONLY points the cursor at clicked position without creating spacer lines or spaces (r.txt Req 1)
        let wsPtrDownX = 0;
        let wsPtrDownY = 0;
        docxWsClickType.addEventListener('pointerdown', e => {
          wsPtrDownX = e.clientX;
          wsPtrDownY = e.clientY;
        });
        docxWsClickType.addEventListener('click', e => {
          if (e.detail >= 2) return;
          if (!isDocxActive() || document.body.classList.contains('reading-mode') || window.DocFlow.currentMode !== 'edit') return;
          if (Date.now() - lastTouchDblTapAt < 500) return;
          if (Math.hypot(e.clientX - wsPtrDownX, e.clientY - wsPtrDownY) > 6) return;
          const sel = window.getSelection();
          if (sel && !sel.isCollapsed) return;
          const target = e.target;
          if (!target || target.closest('a, button, input, select, textarea, .hf-area, .df-img-toolbar, .df-resize-handle, .df-img-move-handle, .df-line-plus-btn, .df-line-popover, .df-table-corner-handle, .doc-note-close-btn, .doc-shape-text-editor')) return;
          const docPage = target.closest('.page');
          if (!docPage) return;
          const flow = docPage.querySelector('.doc-flow');
          if (!flow) return;
          window.DocEditor?.setActiveFlow?.(flow);

          const keptScrollTop = docxWsClickType.scrollTop;
          const hitRange = caretFromCoords(e.clientX, e.clientY);
          if (hitRange && flow.contains(hitRange.startContainer)) {
            if (sel) {
              sel.removeAllRanges();
              sel.addRange(hitRange);
              savedSelection = hitRange.cloneRange();
            }
            docxWsClickType.scrollTop = keptScrollTop;
            return;
          }

          // Clicked outside text inside page margin/padding: focus nearest existing block without modifying document
          const blocks = Array.from(flow.querySelectorAll(':scope > p, :scope > div:not(.doc-page-break), :scope > h1, :scope > h2, :scope > h3, :scope > h4, :scope > h5, :scope > h6, :scope > ul, :scope > ol, :scope > table, :scope > blockquote, :scope > section'));
          let destBlk = blocks[0] || null;
          let atEnd = false;
          if (blocks.length > 0) {
            const firstR = blocks[0].getBoundingClientRect();
            const lastR = blocks[blocks.length - 1].getBoundingClientRect();
            if (e.clientY >= lastR.bottom) {
              destBlk = blocks[blocks.length - 1];
              atEnd = true;
            } else if (e.clientY > firstR.top) {
              for (let i = 0; i < blocks.length; i++) {
                const br = blocks[i].getBoundingClientRect();
                if (e.clientY <= br.bottom + 4) {
                  destBlk = blocks[i];
                  atEnd = e.clientX > (br.left + br.width / 2);
                  break;
                }
              }
            }
          }
          if (destBlk) {
            try { flow.focus({ preventScroll: true }); } catch (_) { flow.focus(); }
            const r = document.createRange();
            r.selectNodeContents(destBlk);
            r.collapse(!atEnd);
            if (sel) {
              sel.removeAllRanges();
              sel.addRange(r);
              savedSelection = r.cloneRange();
            }
          }
          docxWsClickType.scrollTop = keptScrollTop;
        });
      }

      // Mobile / Touchscreen Double-Tap listener (Robust gesture detection on capacitive touchscreens)
      let lastTapTime = 0;
      let lastTapX = 0;
      let lastTapY = 0;
      let touchStartX = 0;
      let touchStartY = 0;
      let touchMoved = false;

      document.addEventListener('touchstart', (e) => {
        if (!e.touches || !e.touches[0]) return;
        touchStartX = e.touches[0].clientX;
        touchStartY = e.touches[0].clientY;
        touchMoved = false;
      }, { passive: true });

      document.addEventListener('touchmove', (e) => {
        if (!e.touches || !e.touches[0]) return;
        const dist = Math.hypot(e.touches[0].clientX - touchStartX, e.touches[0].clientY - touchStartY);
        if (dist > 28) {
          touchMoved = true;
        }
      }, { passive: true });

      document.addEventListener('touchend', (e) => {
        if (!e.changedTouches || !e.changedTouches[0]) return;
        if (touchMoved) {
          lastTapTime = 0;
          return; // Ignore intentional swipe / scroll gestures
        }
        const touch = e.changedTouches[0];
        const target = e.target;

        // Excel & PDF protected
        if (window.DocFlow?.isExcelExtensionDoc?.() || window.DocFlow?.isPdfExtensionDoc?.() || document.querySelector('.excel-spreadsheet-container') || (target && target.closest('.excel-spreadsheet-container, .excel-grid-table'))) return;

        // UI controls protected (ribbon, tabs, topbar, modals)
        if (target && target.closest('.quick-tools, .ribbon-container, .topbar, .tab-bar, .context-menu, .modal, .df-dialog, .hf-area')) return;

        // Verify touch occurred inside editorWrap, DOCX workspace, or active image handles
        const docxWsTouch = getDocxWorkspace();
        const isInsideEditor = (wrap && (wrap.contains(target) || target === wrap)) ||
          (isDocxActive() && docxWsTouch && (docxWsTouch.contains(target) || target === docxWsTouch));
        const isVisualHandle = target && target.closest('.df-resize-handle, .df-img-toolbar, .df-img-move-handle');
        if (!isInsideEditor && !isVisualHandle) return;

        const now = Date.now();
        const timeDiff = now - lastTapTime;
        const dist = Math.hypot(touch.clientX - lastTapX, touch.clientY - lastTapY);

        if (timeDiff >= 30 && timeDiff <= 650 && dist <= 75) {
          // Double-tap successfully detected on mobile!
          lastTapTime = 0;
          lastTouchDblTapAt = now;
          if (e.cancelable) e.preventDefault();
          performClickAndType(touch.clientX, touch.clientY, target, true);
        } else {
          lastTapTime = now;
          lastTapX = touch.clientX;
          lastTapY = touch.clientY;
        }
      }, { passive: false });
    }

    // Universal focus protection: prevent clicking ribbon/toolbar buttons/popovers/steppers from stealing editor focus on desktop, while preventing auto keyboard opening on mobile (Issue 2)
    document.addEventListener('mousedown', e => {
      const isControl = e.target.closest('.ribbon-container, .ribbon-menu-bar, .topbar, .quick-tools, .spacing-popover, .status-bar, .context-menu');
      const isEditableInput = e.target.closest('input:not([readonly]), textarea, select, [contenteditable="true"]');
      if (isControl && !isEditableInput) {
        if (window.DocFlow.currentMode === 'edit') {
          saveSelection();
        }
        if (isMobileView()) {
          // On mobile view: blur active editable elements so virtual keyboard never auto opens (Issue 2)
          if (document.activeElement && (document.activeElement === editor || document.activeElement.isContentEditable || document.activeElement.closest?.('#editor, .excel-grid-table'))) {
            document.activeElement.blur();
          }
        } else {
          e.preventDefault();
        }
      }
    }, true);

    // On mobile touch: touching any menu bar or ribbon button closes/prevents virtual keyboard (Issue 2)
    document.addEventListener('touchstart', e => {
      const isControl = e.target.closest('.ribbon-container, .ribbon-menu-bar, .ribbon-panel, .topbar, #tabBar, .status-bar');
      const isEditableInput = e.target.closest('input:not([readonly]), textarea, select, [contenteditable="true"]');
      if (isControl && !isEditableInput) {
        if (window.DocFlow.currentMode === 'edit') {
          saveSelection();
        }
        if (document.activeElement && (document.activeElement === editor || document.activeElement.isContentEditable || document.activeElement.closest?.('#editor, .excel-grid-table'))) {
          document.activeElement.blur();
        }
      }
    }, { passive: true });

    // When clicking inside editor outside of any table cell, clear active table cell reference (Issue 3)
    editor.addEventListener('click', e => {
      if (!e.target.closest('td, th')) {
        const isExcelDoc = document.body.dataset.mode === 'excel' || !!document.querySelector('#editor .excel-spreadsheet-container');
        if (!isExcelDoc) {
          window._activeExcelCell = null;
        }
      }
    });

    // Continuous Caret & Selection Tracking (Issue 2 & Issue 7)
    document.addEventListener('selectionchange', () => {
      if (window.DocFlow.currentMode === 'edit' && isNodeInActiveDoc(window.getSelection()?.anchorNode)) {
        saveSelection();
        clearTimeout(selChangeTimer);
        selChangeTimer = setTimeout(updateToolbarState, 60);
      }
    });

    // Capture selection on mousedown before focus leaves editor for any button, popover, or container
    document.addEventListener('mousedown', () => {
      if (window.DocFlow?.currentMode === 'edit') {
        const sel = window.getSelection();
        if (sel && sel.rangeCount > 0 && isNodeInActiveDoc(sel.getRangeAt(0).commonAncestorContainer)) {
          saveSelection();
        }
      }
    }, true);

    // On mobile view: touching or clicking any menu bar button, ribbon tab, toolbar button, popover, or header/footer control
    // explicitly blurs any active editable element so virtual keyboard never opens automatically (Issue 1)
    const onMobileMenuTouch = (e) => {
      if (!isMobileView()) return;
      const menuOrRibbonCtrl = e.target.closest(
        '.ribbon-menu-bar, .ribbon-container, .topbar, .fmt-btn, .ribbon-tab-btn, .ribbon-tool-btn, .tab-menu-item, .popover, .dropdown-menu, .spacing-popover, .spacing-opt-item, #layoutHeaderFooterDropdownWrap, #layoutHeaderFooterPopover, .df-hf-delete-btn, .doc-header-area, .doc-footer-area, .df-page-header, .df-page-footer, #headerFooterModal'
      );
      if (menuOrRibbonCtrl && !e.target.closest('input, textarea, .doc-header-editable, .doc-footer-editable')) {
        if (document.activeElement && (
          document.activeElement.isContentEditable ||
          document.activeElement.closest?.('#editor, .excel-grid-table, [contenteditable="true"]')
        )) {
          try { document.activeElement.blur(); } catch (_) { }
        }
      }
    };
    document.addEventListener('touchstart', onMobileMenuTouch, { capture: true, passive: true });
    document.addEventListener('mousedown', onMobileMenuTouch, { capture: true, passive: true });

    // In mobile devices: Header or footer container/buttons must NOT open keyboard automatically (Issue 1)
    // Keyboard only opens when user explicitly clicks/focuses inside an editable text area (.doc-header-editable / .doc-footer-editable)
    const preventHeaderFooterAutoKeyboard = (e) => {
      const hf = e.target.closest('header, footer, .doc-header-area, .doc-footer-area, .df-page-header, .df-page-footer, .topbar, .statusbar, .modal-header, .modal-footer, #headerFooterModal');
      if (hf) {
        const btn = e.target.closest('button, [role="button"], .df-hf-delete-btn, .modal-btn, .modal-close-icon');
        const isEditable = e.target.closest('.doc-header-editable, .doc-footer-editable, input, textarea, [contenteditable="true"]');
        if (btn || !isEditable) {
          if (isMobileView() || e.type === 'touchstart') {
            e.stopPropagation();
            if (btn || e.type === 'touchstart' || e.type === 'pointerdown') {
              e.preventDefault();
            }
            if (document.activeElement && (document.activeElement.isContentEditable || document.activeElement.closest?.('#editor, [contenteditable="true"]'))) {
              try { document.activeElement.blur(); } catch (_) {}
            }
            if (btn && typeof btn.click === 'function' && (e.type === 'touchstart' || e.type === 'pointerdown')) {
              // Trigger button action cleanly without focusing editor or keyboard
              setTimeout(() => {
                try { btn.click(); } catch (_) {}
              }, 10);
            }
          }
        }
      }
    };
    document.addEventListener('touchstart', preventHeaderFooterAutoKeyboard, { capture: true, passive: false });
    document.addEventListener('pointerdown', preventHeaderFooterAutoKeyboard, { capture: true });
    document.addEventListener('mousedown', preventHeaderFooterAutoKeyboard, { capture: true });

    // Return focus to editor whenever a toolbar/ribbon action button or popover item is clicked
    document.addEventListener('click', e => {
      if (window.DocFlow?.currentMode !== 'edit' || !editor) return;
      // Do not auto-focus editor on mobile/touch screens to prevent unwanted keyboard opening (Issue 2)
      if (isMobileView()) return;
      const btn = e.target.closest('.fmt-btn, .ribbon-tool-btn, .spacing-opt-item, .bullet-opt-item, .popover-item, .tab-menu-item');
      if (btn && !e.target.closest('input, textarea, select')) {
        const isModalTrigger = btn.dataset.opensModal || btn.dataset.modal || btn.dataset.openModal ||
          btn.matches('#findBtn, #replaceBtn, #renameDocBtn, #pageSetupBtn, #insertLinkBtn, #insertTableBtn, #mdStatsBtn, #mdCheatSheetBtn, #htmlInspectorBtn, #newDocBtn, #insertImgBtn, #codePreviewBtn');
        if (!isModalTrigger) {
          setTimeout(() => {
            if (document.querySelector('.modal-overlay.show')) return;
            focusEditor();
          }, 40);
        }
      }
    });

    // Read Mode Editing Prevention & Mobile Virtual Keyboard Table Deletion (Issue 2)
    editor.addEventListener('beforeinput', e => {
      if (document.body.classList.contains('reading-mode')) {
        e.preventDefault();
        showToast('Document editing is disabled in Read Mode', 'warning');
        return;
      }
      if (e.inputType === 'deleteContentBackward' || e.inputType === 'deleteContentForward') {
        if (tryRemoveTableOnKey(e.inputType === 'deleteContentForward')) {
          e.preventDefault();
          e.stopPropagation();
          return;
        }
      }
    }, true);

    let typingBatchChars = 0;
    let typingLastTime = 0;

    // Editor Events & Granular History Tracking
    editor.addEventListener('input', (e) => {
      saveSelection();
      notifyChange();

      // Safeguard: if any document table has 0 rows or is reduced to 1 empty row during backspace deletion, clean it up completely (Issue 2)
      if (e.inputType && e.inputType.startsWith('delete')) {
        editor.querySelectorAll('table:not(.excel-grid-table)').forEach(tbl => {
          if (!tbl.closest('.excel-spreadsheet-container')) {
            if (tbl.rows.length === 0 || (tbl.rows.length <= 1 && (tbl.innerText || '').trim() === '')) {
              removeTableCleanly(tbl);
            }
          }
        });
      }

      const isBreakChar = e.data === ' ' || e.data === '\n' || e.inputType === 'insertParagraph' ||
                          e.data === '.' || e.data === ',' || e.data === '!' || e.data === '?' ||
                          e.data === ';' || e.data === ':';

      if (isBreakChar) {
        saveSnapshot();
        typingBatchChars = 0;
      } else {
        typingBatchChars++;
        const now = Date.now();
        if (typingBatchChars >= 8 || (now - typingLastTime > 1200 && typingBatchChars > 0)) {
          saveSnapshot();
          typingBatchChars = 0;
          typingLastTime = now;
        } else {
          debouncedSnapshot(400);
        }
      }
    });

    // Granular undo/redo on word boundaries, spaces, punctuation and enter
    editor.addEventListener('keydown', e => {
      if (document.body.classList.contains('reading-mode')) {
        const modKeys = ['Backspace', 'Delete', 'Enter', 'Tab'];
        if (modKeys.includes(e.key) || (!e.ctrlKey && !e.metaKey && !e.altKey && e.key.length === 1)) {
          e.preventDefault();
          showToast('Document editing is disabled in Read Mode', 'warning');
          return;
        }
      }

      if (e.key === 'Backspace' || e.key === 'Delete') {
        // Fast non-freezing large multi-block selection deletion in standard editor
        const sel = window.getSelection();
        if (sel && sel.rangeCount > 0 && !sel.isCollapsed &&
            !document.body.classList.contains('docx-mode') &&
            !document.body.classList.contains('slide-deck-mode') &&
            !editor.querySelector('.excel-spreadsheet-container')) {
          const range = sel.getRangeAt(0);
          const anc = range.commonAncestorContainer;
          const ancEl = anc.nodeType === 1 ? anc : anc.parentElement;
          if (!ancEl?.closest?.('pre.html-code-view, pre.md-code-view')) {
            const topChildren = editor.children;
            if (topChildren.length >= 80) {
              saveSnapshot(true);
              const fullEditorRange = document.createRange();
              fullEditorRange.selectNodeContents(editor);
              const isAllSelected =
                range.compareBoundaryPoints(Range.START_TO_START, fullEditorRange) <= 0 &&
                range.compareBoundaryPoints(Range.END_TO_END, fullEditorRange) >= 0;
              if (isAllSelected) {
                e.preventDefault();
                editor.innerHTML = '<p><br></p>';
                const r = document.createRange();
                r.selectNodeContents(editor.firstElementChild);
                r.collapse(true);
                sel.removeAllRanges();
                sel.addRange(r);
                notifyChange(true);
                saveSnapshot(true);
                return;
              }
              // Count top-level blocks intersected cleanly in O(N) without Blink block-merge freeze
              let intersected = 0;
              for (let i = 0; i < topChildren.length; i++) {
                if (range.intersectsNode(topChildren[i]) && ++intersected >= 60) break;
              }
              if (intersected >= 60) {
                e.preventDefault();
                range.deleteContents();
                if (!editor.firstElementChild && !editor.textContent.trim()) {
                  editor.innerHTML = '<p><br></p>';
                }
                range.collapse(true);
                sel.removeAllRanges();
                sel.addRange(range);
                notifyChange(true);
                saveSnapshot(true);
                return;
              }
            }
          }
        }
        if (!editor._inDeleteSeq) {
          saveSnapshot();
          editor._inDeleteSeq = true;
          clearTimeout(editor._deleteSeqTimer);
          editor._deleteSeqTimer = setTimeout(() => { editor._inDeleteSeq = false; saveSnapshot(); }, 500);
        }
      }
    });

    const handleDocMouseUp = () => {
      saveSelection();
      applyFormatPainterToSelection();
      updateToolbarState();
      updateCursorPos();
    };
    editor.addEventListener('mouseup', handleDocMouseUp);

    const handleDocKeyUp = () => {
      saveSelection();
      updateToolbarState();
      updateCursorPos();
    };
    editor.addEventListener('keyup', handleDocKeyUp);

    editor.addEventListener('mousedown', e => {
      if (!e.target.closest('td, th, table')) {
        window._activeExcelCell = null;
      }
    });

    const handleDocClick = e => {
      updateCursorPos();
      if (!e.target.closest('td, th, table')) {
        window._activeExcelCell = null;
      }
      const link = e.target.closest('a');
      if (link && isNodeInActiveDoc(link)) {
        const href = link.getAttribute('href');
        if (href !== null) {
          e.preventDefault();
          showLinkBubble(link, href);
          // If clicked in read-only mode or with Ctrl/Cmd key: open external link safely without reloading current app
          if ((e.ctrlKey || e.metaKey || window.DocFlow.currentMode !== 'edit' || document.body.classList.contains('reading-mode')) &&
              href && !href.startsWith('#') && !/^\s*javascript:/i.test(href)) {
            window.open(href, '_blank', 'noopener,noreferrer');
          }
        }
      } else if (!e.target.closest('.df-link-bubble')) {
        removeLinkBubble();
      }
    };
    editor.addEventListener('click', handleDocClick);

    const docxWsInit = getDocxWorkspace();
    if (docxWsInit && !docxWsInit._dfEditorBound) {
      docxWsInit._dfEditorBound = true;
      docxWsInit.addEventListener('mouseup', () => { if (isDocxActive()) handleDocMouseUp(); });
      docxWsInit.addEventListener('keyup', () => { if (isDocxActive()) handleDocKeyUp(); });
      docxWsInit.addEventListener('click', e => { if (isDocxActive()) handleDocClick(e); });
    }

    // Tab key inserts 4 non-breaking spaces & Contextual Ctrl+A (Issue 5)
    editor.addEventListener('keydown', e => {
      if (e.key === 'Tab') {
        if (document.body.classList.contains('reading-mode') || window.DocFlow.currentMode !== 'edit') return;
        e.preventDefault();
        insertHtmlAtCursor('&nbsp;&nbsp;&nbsp;&nbsp;');
      } else if ((e.ctrlKey || e.metaKey) && (e.key === 'a' || e.key === 'A')) {
        const noteOrShape = e.target.closest?.('.doc-note-body, .excel-note-body, .doc-shape-text-editor, .doc-note-title') ||
          (window.getSelection()?.anchorNode?.parentElement?.closest?.('.doc-note-body, .excel-note-body, .doc-shape-text-editor, .doc-note-title'));
        if (noteOrShape) {
          e.preventDefault();
          e.stopPropagation();
          const range = document.createRange();
          range.selectNodeContents(noteOrShape);
          const sel = window.getSelection();
          if (sel) {
            sel.removeAllRanges();
            sel.addRange(range);
          }
          return;
        }

        const excelContainer = editor.querySelector('.excel-spreadsheet-container') || e.target.closest('.excel-spreadsheet-container');
        if (excelContainer) {
          e.preventDefault();
          e.stopPropagation();
          const table = excelContainer.querySelector('.excel-grid-table');
          if (table) {
            const allTds = table.querySelectorAll('tbody td');
            allTds.forEach(td => td.classList.add('excel-cell-selected'));
            showToast(`All ${allTds.length} spreadsheet cells selected`, 'info');
            updateToolbarState();
          }
          return;
        }
        // PowerPoint slides: Ctrl+A must select all slide card contents without leaving the card or selecting the card itself
        const isPptDeck = document.body.classList.contains('slide-deck-mode') ||
          !!e.target.closest?.('.pptx-slide-card, .pptx-slide-wrapper');
        if (isPptDeck) {
          const speakerNotes = e.target.closest?.('.slide-speaker-notes');
          if (speakerNotes) {
            const notesContent = speakerNotes.querySelector('.slide-speaker-notes-content') || speakerNotes;
            e.preventDefault();
            e.stopPropagation();
            const range = document.createRange();
            range.selectNodeContents(notesContent);
            const s = window.getSelection();
            if (s) {
              s.removeAllRanges();
              s.addRange(range);
            }
            return;
          }
          if (e.target && (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA')) return;

          const s = window.getSelection();
          let selNode = s && s.rangeCount ? s.getRangeAt(0).commonAncestorContainer : null;
          if (selNode && selNode.nodeType === Node.TEXT_NODE) selNode = selNode.parentElement;
          const activeSlideWrap = e.target.closest?.('.pptx-slide-wrapper') ||
            selNode?.closest?.('.pptx-slide-wrapper') ||
            editor.querySelector('.pptx-slide-wrapper.active-slide') ||
            editor.querySelector('.pptx-slide-wrapper');
          const targetCard = e.target.closest?.('.pptx-slide-card') ||
            selNode?.closest?.('.pptx-slide-card') ||
            activeSlideWrap?.querySelector?.('.pptx-slide-card') ||
            editor.querySelector('.pptx-slide-card');

          if (targetCard) {
            e.preventDefault();
            e.stopPropagation();
            window.DocFlow?.ImageManager?.deselectImage?.();
            window.DocFlow?.ImageManager?.deselectLine?.();
            if (targetCard.childNodes.length === 0) {
              const emptyP = document.createElement('p');
              emptyP.innerHTML = '<br>';
              targetCard.appendChild(emptyP);
            }
            try { targetCard.focus({ preventScroll: true }); } catch (_) {}
            const range = document.createRange();
            range.selectNodeContents(targetCard);
            if (s) {
              s.removeAllRanges();
              s.addRange(range);
              savedSelection = range.cloneRange();
            }
            return;
          }
        }

        const sel = window.getSelection();
        if (sel && sel.rangeCount) {
          let node = sel.getRangeAt(0).commonAncestorContainer;
          if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;

          // 1. If inside an inner sub-container (rectangle, card, title box, content box, table cell, quote)
          const subContainer = node.closest(
            '.slide-freeform-rect, .slide-nested-card, .slide-title-box, .slide-content-box, td, th, blockquote, .doc-shape-container'
          );
          if (subContainer) {
            e.preventDefault();
            e.stopPropagation();
            const range = document.createRange();
            range.selectNodeContents(subContainer);
            sel.removeAllRanges();
            sel.addRange(range);
            return;
          }

          // 2. If inside a PPT slide card / wrapper
          const slideCard = node.closest('.pptx-slide-card') || node.closest('.pptx-slide-wrapper');
          if (slideCard) {
            e.preventDefault();
            e.stopPropagation();
            const targetCard = slideCard.classList.contains('pptx-slide-card') ? slideCard : (slideCard.querySelector('.pptx-slide-card') || slideCard);
            const range = document.createRange();
            range.selectNodeContents(targetCard);
            sel.removeAllRanges();
            sel.addRange(range);
            return;
          }

          // 3. Header & Footer Select-All Support (Issue 2)
          // If editing inside header editable area
          const headerEditable = node.closest('.doc-header-editable');
          if (headerEditable) {
            e.preventDefault();
            e.stopPropagation();
            const range = document.createRange();
            range.selectNodeContents(headerEditable);
            sel.removeAllRanges();
            sel.addRange(range);
            return;
          }

          // If editing inside footer editable area
          const footerEditable = node.closest('.doc-footer-editable');
          if (footerEditable) {
            e.preventDefault();
            e.stopPropagation();
            const range = document.createRange();
            range.selectNodeContents(footerEditable);
            sel.removeAllRanges();
            sel.addRange(range);
            return;
          }

          // If document has header or footer applied, select all content in body (like Microsoft Word)
          const hasHeaderOrFooter = editor.querySelector('.doc-header-area, .doc-footer-area, .df-page-header, .df-page-footer');
          if (hasHeaderOrFooter) {
            const pageBodies = Array.from(editor.querySelectorAll('.df-page-body, .doc-content-body'));
            if (pageBodies.length === 1) {
              e.preventDefault();
              e.stopPropagation();
              const range = document.createRange();
              range.selectNodeContents(pageBodies[0]);
              sel.removeAllRanges();
              sel.addRange(range);
              return;
            } else if (pageBodies.length > 1) {
              e.preventDefault();
              e.stopPropagation();
              const curBody = node.closest('.df-page-body, .doc-content-body');
              const range = document.createRange();
              if (curBody) {
                range.selectNodeContents(curBody);
              } else {
                range.setStart(pageBodies[0], 0);
                const last = pageBodies[pageBodies.length - 1];
                range.setEnd(last, last.childNodes.length);
              }
              sel.removeAllRanges();
              sel.addRange(range);
              return;
            } else {
              // Header/footer exists directly on editor children without .df-page-body wrapper
              const contentNodes = Array.from(editor.childNodes).filter(n =>
                !(n.nodeType === 1 && (n.classList.contains('doc-header-area') || n.classList.contains('doc-footer-area') || n.classList.contains('df-page-header') || n.classList.contains('df-page-footer') || n.classList.contains('doc-watermark-overlay') || n.classList.contains('editor-ruler')))
              );
              if (contentNodes.length > 0) {
                e.preventDefault();
                e.stopPropagation();
                const range = document.createRange();
                range.setStartBefore(contentNodes[0]);
                range.setEndAfter(contentNodes[contentNodes.length - 1]);
                sel.removeAllRanges();
                sel.addRange(range);
                return;
              }
            }
          }
        }
      } else if (e.key === 'Backspace' || e.key === 'Delete') {
        // Table Removal Support (Issue 2)
        if (tryRemoveTableOnKey(e.key === 'Delete')) {
          e.preventDefault();
          e.stopPropagation();
          return;
        }

        // PPTX slide cards have dedicated Backspace/Delete protection in app.js (preserves card/chrome cleanly)
        const sel = window.getSelection();
        if (sel && sel.rangeCount) {
          let node = sel.getRangeAt(0).commonAncestorContainer;
          if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;
          if (node?.closest?.('.pptx-slide-card')) return;
        }
      }
    });

    // Global Keydown Handler for Ctrl+\ (Problem 5: Clear format warning)
    document.addEventListener('keydown', e => {
      if ((e.ctrlKey || e.metaKey) && (e.key === '\\' || e.code === 'Backslash')) {
        e.preventDefault();
        e.stopPropagation();
        openModal('#clearFormatModal');
        return;
      }
    });

    let isSelectingText = false;
    document.addEventListener('pointerdown', e => {
      if (isNodeInActiveDoc(e.target) || (editor && editor.contains(e.target))) isSelectingText = true;
    }, { capture: true, passive: true });
    document.addEventListener('pointerup', () => { isSelectingText = false; }, { capture: true, passive: true });
    document.addEventListener('pointercancel', () => { isSelectingText = false; }, { capture: true, passive: true });

    // Selection Change Listener (Keeps formatting buttons in sync with cursor & prevents lost focus - Issue 2 & Issue 3)
    document.addEventListener('selectionchange', () => {
      if (window.DocFlow.currentMode !== 'edit') return;
      const docxWs = document.getElementById('workspace');
      try {
        const sel = window.getSelection();
        const inDocx = docxWs && document.body.classList.contains('docx-mode') && sel && sel.rangeCount > 0 && docxWs.contains(sel.getRangeAt(0).commonAncestorContainer);
        if (sel && sel.rangeCount > 0 && (inDocx || (editor && (editor.contains(sel.getRangeAt(0).commonAncestorContainer) || editor === sel.getRangeAt(0).commonAncestorContainer)))) {
          savedSelection = sel.getRangeAt(0).cloneRange();
          let node = sel.getRangeAt(0).commonAncestorContainer;
          if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;
          const tbl = node ? node.closest?.('table.doc-table, #editor table:not(.excel-grid-table), #workspace .doc-flow table:not(.excel-grid-table)') : null;
          if (tbl && !tbl.closest('.excel-spreadsheet-container')) {
            activeTable = tbl;
            positionTableHandles(tbl);
          }
        }
      } catch (e) { }
      if (isSelectingText) return; // Prevent scroll or DOM work during active user drag/selection
      clearTimeout(selChangeTimer);
      selChangeTimer = setTimeout(() => {
        try {
          const sel = window.getSelection();
          const inDocx = docxWs && document.body.classList.contains('docx-mode') && sel && sel.rangeCount > 0 && docxWs.contains(sel.getRangeAt(0).commonAncestorContainer);
          if (sel && sel.rangeCount && (inDocx || (editor && editor.contains(sel.getRangeAt(0).commonAncestorContainer)))) {
            updateToolbarState();
            updateCursorPos();
          }
        } catch (e) { }
      }, 100);
    });

    // Mobile Smooth Text Selection Autoscroll & Unwanted Auto-Scroll Prevention (e.txt Issues 1 & 2)
    initMobileScrollControl();
  }

  // Mobile Smooth Text Selection Autoscroll & Unwanted Auto-Scroll Prevention (e.txt Issues 1 & 2)
  function initMobileScrollControl() {
    const editorWrap = document.getElementById('editorWrap');
    if (!editorWrap || !editor) return;

    let userManualScrollTop = editorWrap.scrollTop;
    let isManualTouchScrolling = false;
    let isApplyingControlledScroll = false;
    let touchStartY = 0;
    let touchStartX = 0;
    let lockAutoScrollUntil = 0;
    let isSelectingOrDraggingSelection = false;
    let selectionEdgeScrollRaf = null;
    let lastControlledScrollTop = editorWrap.scrollTop;

    // Track touch interactions
    document.addEventListener('touchstart', e => {
      if (!isMobileView() || !e.touches || !e.touches[0]) return;
      const t = e.touches[0];
      touchStartY = t.clientY;
      touchStartX = t.clientX;
      isManualTouchScrolling = false;

      const sel = window.getSelection();
      const hasRange = sel && sel.rangeCount > 0 && !sel.isCollapsed && editor.contains(sel.anchorNode);

      if (hasRange) {
        isSelectingOrDraggingSelection = true;
      } else {
        isSelectingOrDraggingSelection = false;
        // User touched to tap/place cursor or begin potential manual scroll
        userManualScrollTop = editorWrap.scrollTop;
        lastControlledScrollTop = editorWrap.scrollTop;
        // Lock unwanted automatic scroll jumps for 700ms on tap
        lockAutoScrollUntil = Date.now() + 700;
      }
    }, { capture: true, passive: true });

    document.addEventListener('touchmove', e => {
      if (!isMobileView() || !e.touches || !e.touches[0]) return;
      const t = e.touches[0];
      const dy = t.clientY - touchStartY;
      const dx = t.clientX - touchStartX;

      const sel = window.getSelection();
      const hasRange = sel && sel.rangeCount > 0 && !sel.isCollapsed && editor.contains(sel.anchorNode);

      if (hasRange) {
        isSelectingOrDraggingSelection = true;
      }

      // If user drags finger > 8px vertically and is NOT dragging a text selection, this is an intentional manual scroll!
      if (!isSelectingOrDraggingSelection && Math.abs(dy) > 8 && Math.abs(dy) > Math.abs(dx)) {
        isManualTouchScrolling = true;
        lockAutoScrollUntil = 0; // Immediately allow manual scrolling
        userManualScrollTop = editorWrap.scrollTop;
      }

      // Issue 1: Handle text selection edge dragging (slow, gentle, accurate autoscroll)
      if (isSelectingOrDraggingSelection) {
        const topEdge = 70;
        const bottomEdge = window.innerHeight - 70;
        if (t.clientY < topEdge) {
          startGentleSelectionEdgeScroll(-1);
        } else if (t.clientY > bottomEdge) {
          startGentleSelectionEdgeScroll(1);
        } else {
          stopGentleSelectionEdgeScroll();
        }
      }
    }, { capture: true, passive: true });

    const onTouchEnd = () => {
      if (!isMobileView()) return;
      stopGentleSelectionEdgeScroll();

      const sel = window.getSelection();
      if (!sel || sel.rangeCount === 0 || sel.isCollapsed) {
        isSelectingOrDraggingSelection = false;
      }

      // Allow inertia scroll to complete before clearing manual scroll flag
      setTimeout(() => {
        isManualTouchScrolling = false;
        if (!isSelectingOrDraggingSelection && Date.now() >= lockAutoScrollUntil) {
          userManualScrollTop = editorWrap.scrollTop;
          lastControlledScrollTop = editorWrap.scrollTop;
        }
      }, 150);
    };

    document.addEventListener('touchend', onTouchEnd, { capture: true, passive: true });
    document.addEventListener('touchcancel', onTouchEnd, { capture: true, passive: true });

    // Track text selection state changes
    document.addEventListener('selectionchange', () => {
      if (!isMobileView()) return;
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0 && !sel.isCollapsed && editor.contains(sel.anchorNode)) {
        isSelectingOrDraggingSelection = true;
      } else {
        isSelectingOrDraggingSelection = false;
        stopGentleSelectionEdgeScroll();
        // Cursor placement / collapsed selection change: preserve position
        if (!isManualTouchScrolling) {
          lockAutoScrollUntil = Date.now() + 600;
        }
      }
    });

    // Gentle edge scroll loop during selection handle dragging (Issue 1)
    function startGentleSelectionEdgeScroll(dir) {
      if (selectionEdgeScrollRaf) return;
      const step = () => {
        if (!isSelectingOrDraggingSelection) {
          stopGentleSelectionEdgeScroll();
          return;
        }
        isApplyingControlledScroll = true;
        // Gentle, slow step of 3px per frame (smooth and accurate)
        editorWrap.scrollTop += dir * 3;
        lastControlledScrollTop = editorWrap.scrollTop;
        userManualScrollTop = editorWrap.scrollTop;
        isApplyingControlledScroll = false;
        selectionEdgeScrollRaf = requestAnimationFrame(step);
      };
      selectionEdgeScrollRaf = requestAnimationFrame(step);
    }

    function stopGentleSelectionEdgeScroll() {
      if (selectionEdgeScrollRaf) {
        cancelAnimationFrame(selectionEdgeScrollRaf);
        selectionEdgeScrollRaf = null;
      }
    }

    // Lock unwanted scroll during typing and keyboard editing actions (Issue 2)
    const lockScrollOnEdit = () => {
      if (!isMobileView()) return;
      userManualScrollTop = editorWrap.scrollTop;
      lastControlledScrollTop = editorWrap.scrollTop;
      lockAutoScrollUntil = Date.now() + 700;
    };

    editor.addEventListener('beforeinput', lockScrollOnEdit, { capture: true });
    editor.addEventListener('input', lockScrollOnEdit, { capture: true });
    editor.addEventListener('keydown', lockScrollOnEdit, { capture: true });
    editor.addEventListener('keyup', lockScrollOnEdit, { capture: true });
    editor.addEventListener('focus', lockScrollOnEdit, { capture: true });

    if (window.visualViewport) {
      window.visualViewport.addEventListener('resize', () => {
        if (!isMobileView()) return;
        lockScrollOnEdit();
        // When keyboard opens, ensure bottom padding so user can manually scroll if needed
        const vv = window.visualViewport;
        const kbHeight = Math.max(0, window.innerHeight - vv.height);
        if (kbHeight > 80) {
          editorWrap.style.setProperty('padding-bottom', `${kbHeight + 80}px`, 'important');
        } else {
          editorWrap.style.removeProperty('padding-bottom');
        }
      });
    }

    // Scroll Interceptor: Controls selection speed and suppresses unwanted auto-scroll
    editorWrap.addEventListener('scroll', () => {
      if (!isMobileView() || isApplyingControlledScroll) return;

      // Issue 1: Slow down fast automatic scrolling during text selection handle dragging
      if (isSelectingOrDraggingSelection) {
        const rawDelta = editorWrap.scrollTop - lastControlledScrollTop;
        const MAX_SELECTION_STEP = 4; // strictly cap scroll speed to 4px per event tick

        if (Math.abs(rawDelta) > MAX_SELECTION_STEP) {
          isApplyingControlledScroll = true;
          const dampedTop = lastControlledScrollTop + Math.sign(rawDelta) * MAX_SELECTION_STEP;
          editorWrap.scrollTop = dampedTop;
          lastControlledScrollTop = dampedTop;
          userManualScrollTop = dampedTop;
          isApplyingControlledScroll = false;
          return;
        }
        lastControlledScrollTop = editorWrap.scrollTop;
        userManualScrollTop = editorWrap.scrollTop;
        return;
      }

      // Issue 2: Prevent unwanted automatic scrolling when user types, moves cursor, or places caret
      if (Date.now() < lockAutoScrollUntil && !isManualTouchScrolling && !document.body.classList.contains('slide-deck-mode')) {
        isApplyingControlledScroll = true;
        editorWrap.scrollTop = userManualScrollTop;
        lastControlledScrollTop = userManualScrollTop;
        isApplyingControlledScroll = false;
        return;
      }

      // When user manually scrolls, update their preferred scroll position
      if (isManualTouchScrolling) {
        userManualScrollTop = editorWrap.scrollTop;
        lastControlledScrollTop = editorWrap.scrollTop;
      }
    }, { capture: true, passive: false });
  }

  // Export module
  window.DocFlow = window.DocFlow || {};
  window.DocFlow.sanitizePastedHtml = sanitizePastedHtml;
  window.DocFlow.getDocFormatKind = getDocFormatKind;
  window.DocFlow.Editor = {
    initEditor,
    isMobileView,
    getDocFormatKind,
    sanitizePastedHtml,
    insertCleanTextAtCursor,
    saveSelection,
    restoreSelection,
    getSavedSelection: () => savedSelection,
    setCursorToStart,
    focusEditor,
    insertNodeAtCursor,
    insertHtmlAtCursor,
    execCmd,
    saveSnapshot,
    debouncedSnapshot,
    resetHistoryForTab,
    updateUndoRedoUI,
    undo,
    redo,
    updateCounts,
    updateCursorPos,
    updateToolbarState,
    notifyChange,
    setFontSize,
    applyListStyle,
    applyLineSpacing,
    clearFormatting,
    changeTextCase,
    toggleFormatPainter,
    resetFormatPainter,
    sortSelectedTextOrTable,
    applyTextShadow,
    toggleTextShadow,
    openLineModal,
    insertCustomLine,
    toggleWordWrap,
    insertColumnBreak,
    writeAfterElement
  };

})(window);
