/**
 * DocFlow — Document Importers (DOCX, XLSX, CSV, MD, TXT, HTML) & Exporters
 */

(function (window) {
  'use strict';

  const { $, $$, escHtml, showToast } = window.DocFlow.UI;

  const SUPPORTED_DOC_EXTS = ['docx', 'pdf', 'txt', 'html', 'htm', 'csv', 'md', 'markdown', 'xlsx', 'xls', 'pptx', 'ppt'];

  // Helper download blob
  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 100);
  }

  function getBaseName() {
    const display = $('#fileNameDisplay');
    const name = (display ? display.textContent : 'document') || 'document';
    return name.replace(/\.[^.]+$/, '') || 'document';
  }

  let lastParsedDocxMeta = null;

  const UI_CHROME_SELECTOR = [
    '.df-img-toolbar', '.df-resize-handle', '.df-img-move-handle',
    '.df-line-plus-btn', '.df-line-move-handle', '.df-line-resize-handle', '.df-line-popover',
    '.df-table-move-handle', '.df-table-corner-handle', '.df-table-delete-btn',
    '#dfTableResizeGuide', '#dfImgResizeOverlay', '.df-hf-delete-btn',
    '.doc-note-close-btn', '.excel-note-close-btn', '.doc-note-tools',
    '.doc-note-colors', '.doc-note-header-color-btn',
    '.slide-quick-action-bar', '.slide-plus-action-btn', '.slide-plus-menu',
    '.slide-overflow-warning', '.docx-resize-handle', '.excel-formula-bar'
  ].join(', ');

  const TRANSIENT_CHROME_SELECTOR = [
    '.df-img-toolbar', '.df-resize-handle', '.df-img-move-handle',
    '.df-line-plus-btn', '.df-line-move-handle', '.df-line-resize-handle', '.df-line-popover',
    '.df-table-move-handle', '.df-table-corner-handle', '.df-table-delete-btn',
    '#dfTableResizeGuide', '#dfImgResizeOverlay', '.df-hf-delete-btn', '.docx-resize-handle'
  ].join(', ');

  const NAMED_HEX_COLORS = {
    black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF',
    yellow: 'FFFF00', orange: 'FFA500', purple: '800080', pink: 'FFC0CB', cyan: '00FFFF',
    magenta: 'FF00FF', gray: '808080', grey: '808080', silver: 'C0C0C0', maroon: '800000',
    olive: '808000', lime: '00FF00', teal: '008080', navy: '000080', aqua: '00FFFF',
    fuchsia: 'FF00FF', gold: 'FFD700', coral: 'FF7F50', tomato: 'FF6347', crimson: 'DC143C',
    indigo: '4B0082', violet: 'EE82EE', brown: 'A52A2A', amber: 'F59E0B', skyblue: '87CEEB',
    slate: '64748B', lightgray: 'D3D3D3', lightgrey: 'D3D3D3', darkgray: 'A9A9A9'
  };

  function toHexColor(col) {
    if (!col || typeof col !== 'string') return null;
    const c = col.trim();
    if (!c || /^(inherit|transparent|initial|unset|none|auto)$/i.test(c)) return null;
    const named = NAMED_HEX_COLORS[c.toLowerCase()];
    if (named) return named;
    if (c.startsWith('#')) {
      let hex = c.slice(1).trim();
      if (/^[0-9a-f]{3}$/i.test(hex)) {
        hex = hex.split('').map(ch => ch + ch).join('');
      } else if (/^[0-9a-f]{8}$/i.test(hex)) {
        if (hex.slice(6).toLowerCase() === '00') return null;
        hex = hex.slice(0, 6);
      }
      return /^[0-9a-f]{6}$/i.test(hex) ? hex.toUpperCase() : null;
    }
    const m = c.match(/rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)(?:\s*,\s*([\d.]+))?\s*\)/i);
    if (m) {
      if (m[4] !== undefined && parseFloat(m[4]) <= 0.01) return null;
      const toHex = (n) => Math.max(0, Math.min(255, Math.round(parseFloat(n)))).toString(16).padStart(2, '0');
      return `${toHex(m[1])}${toHex(m[2])}${toHex(m[3])}`.toUpperCase();
    }
    return null;
  }

  function resolvePageBackground(isDocxActive) {
    if (isDocxActive) {
      const wp = document.getElementById('wordpageApp');
      const v = wp?.style.getPropertyValue('--docx-page-bg')?.trim();
      if (v && v !== 'transparent') return v;
      const pageBg = wp?.querySelector('.page')?.style?.backgroundColor;
      if (pageBg && pageBg !== 'transparent') return pageBg;
      return '';
    }
    const ed = $('#editor');
    if (ed && ed.style.backgroundColor && ed.style.backgroundColor !== 'transparent') {
      return ed.style.backgroundColor;
    }
    return '';
  }

  function prepareExportClone(sourceEl, opts = {}) {
    const { stripInteractiveUi = true, rasterizeCanvases = true } = opts;
    const container = document.createElement('div');
    if (!sourceEl) return { clone: container, html: '<p><br></p>' };

    const clone = sourceEl.cloneNode(true);

    // Freeze live <canvas> charts into raster PNG <img> elements while pixels are live
    if (rasterizeCanvases) {
      const liveCanvases = Array.from(sourceEl.querySelectorAll('canvas'));
      const cloneCanvases = Array.from(clone.querySelectorAll('canvas'));
      cloneCanvases.forEach((cc, idx) => {
        const live = liveCanvases[idx];
        let dataUrl = '';
        let w = cc.width || 0;
        let h = cc.height || 0;
        try {
          if (live && live.width > 0 && live.height > 0) {
            dataUrl = live.toDataURL('image/png');
            w = live.offsetWidth || live.width;
            h = live.offsetHeight || live.height;
          }
        } catch (_) {}
        if (dataUrl) {
          const img = document.createElement('img');
          img.src = dataUrl;
          img.alt = 'Chart';
          img.className = ((cc.className || '') + ' df-rasterized-canvas').trim();
          const prevStyle = cc.getAttribute('style') || '';
          const sizeStyle = (w > 0 && h > 0) ? `width:${Math.round(w)}px;height:${Math.round(h)}px;` : '';
          img.setAttribute('style', `${prevStyle};${sizeStyle}max-width:100%;display:block;`.replace(/^;+/, ''));
          cc.replaceWith(img);
        }
      });
    }

    // Snapshot rendered dimensions on live <img> / <svg> elements for OOXML exporters
    const liveImgs = Array.from(sourceEl.querySelectorAll('img'));
    const cloneImgs = Array.from(clone.querySelectorAll('img'));
    cloneImgs.forEach((ci, idx) => {
      const li = liveImgs[idx];
      if (!li) return;
      const w = Math.round(li.offsetWidth || li.naturalWidth || 0);
      const h = Math.round(li.offsetHeight || li.naturalHeight || 0);
      if (w > 0 && h > 0) {
        ci.dataset.dfMeasuredW = String(w);
        ci.dataset.dfMeasuredH = String(h);
      }
    });

    clone.querySelectorAll(stripInteractiveUi ? UI_CHROME_SELECTOR : TRANSIENT_CHROME_SELECTOR).forEach(el => el.remove());

    clone.querySelectorAll('.find-highlight, .find-current').forEach(span => {
      span.replaceWith(document.createTextNode(span.textContent));
    });
    clone.querySelectorAll('.df-selected-img, .df-selected-line, .df-selected-shape, .active-slide').forEach(el => {
      el.classList.remove('df-selected-img', 'df-selected-line', 'df-selected-shape', 'active-slide');
      if (el.style?.outline) el.style.outline = '';
    });

    while (container.firstChild) container.removeChild(container.firstChild);
    Array.from(clone.childNodes).forEach(n => container.appendChild(n));
    container.normalize();
    return { clone: container, html: container.innerHTML };
  }

  async function svgElementToPngBase64(svgEl, targetW = 140, targetH = 140) {
    if (!svgEl) return null;
    try {
      const svgClone = svgEl.cloneNode(true);
      if (!svgClone.getAttribute('xmlns')) svgClone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
      // Resolve CSS var(...) and inherited fill/stroke/color values from live DOM before offscreen serialization
      const rootCS = window.getComputedStyle ? window.getComputedStyle(document.documentElement) : null;
      const resolveCssVal = (raw, elRef) => {
        if (!raw || typeof raw !== 'string' || !raw.includes('var(')) return raw;
        return raw.replace(/var\((--[a-zA-Z0-9_-]+)(?:\s*,\s*([^)]+))?\)/g, (_, vName, fb) => {
          let resolved = elRef && window.getComputedStyle ? window.getComputedStyle(elRef).getPropertyValue(vName).trim() : '';
          if (!resolved && rootCS) resolved = rootCS.getPropertyValue(vName).trim();
          return resolved || (fb ? fb.trim() : '#2563eb');
        });
      };
      const origNodes = [svgEl, ...svgEl.querySelectorAll('*')];
      const cloneNodes = [svgClone, ...svgClone.querySelectorAll('*')];
      for (let i = 0; i < Math.min(origNodes.length, cloneNodes.length); i++) {
        const oe = origNodes[i];
        const ce = cloneNodes[i];
        ['fill', 'stroke', 'color', 'stop-color'].forEach(attr => {
          const av = ce.getAttribute(attr);
          if (av && av.includes('var(')) ce.setAttribute(attr, resolveCssVal(av, oe));
        });
        if (ce.style) {
          if (ce.style.fill && ce.style.fill.includes('var(')) ce.style.fill = resolveCssVal(ce.style.fill, oe);
          if (ce.style.stroke && ce.style.stroke.includes('var(')) ce.style.stroke = resolveCssVal(ce.style.stroke, oe);
          if (ce.style.color && ce.style.color.includes('var(')) ce.style.color = resolveCssVal(ce.style.color, oe);
        }
      }
      const w = Math.max(24, Math.min(900, Math.round(targetW || parseFloat(svgClone.getAttribute('width')) || 140)));
      const h = Math.max(24, Math.min(900, Math.round(targetH || parseFloat(svgClone.getAttribute('height')) || 140)));
      svgClone.setAttribute('width', String(w));
      svgClone.setAttribute('height', String(h));
      const xml = new XMLSerializer().serializeToString(svgClone);
      const blobUrl = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(xml);
      return await new Promise((resolve) => {
        const img = new Image();
        const timer = setTimeout(() => resolve(null), 350);
        img.onload = () => {
          clearTimeout(timer);
          try {
            const c = document.createElement('canvas');
            c.width = w * 2;
            c.height = h * 2;
            const ctx = c.getContext('2d');
            if (!ctx) { resolve(null); return; }
            ctx.scale(2, 2);
            ctx.drawImage(img, 0, 0, w, h);
            resolve(c.toDataURL('image/png').split(',')[1] || null);
          } catch (_) {
            resolve(null);
          }
        };
        img.onerror = () => { clearTimeout(timer); resolve(null); };
        img.src = blobUrl;
      });
    } catch (_) {
      return null;
    }
  }

  const DOCFLOW_PORTABLE_STYLES = `
    * { box-sizing: border-box; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
    body { font-family: Georgia, 'Times New Roman', serif; max-width: 816px; margin: 32px auto; padding: 24px 36px; line-height: 1.7; color: #1a1a1a; font-size: 15px; background: #ffffff; }
    #docflow-html-root, #docflow-content-root { position: relative; min-height: 100%; width: 100%; }
    h1 { font-size: 28px; margin: 20px 0 10px; font-family: sans-serif; }
    h2 { font-size: 22px; margin: 18px 0 8px; font-family: sans-serif; }
    h3 { font-size: 18px; margin: 14px 0 6px; font-family: sans-serif; }
    table { border-collapse: collapse; width: 100%; margin: 14px 0; }
    td, th { border: 1px solid #cbd5e1; padding: 8px 12px; vertical-align: top; }
    th { background: #f1f5f9; font-weight: 600; }
    img { max-width: 100%; height: auto; border-radius: 4px; }
    blockquote { border-left: 4px solid #e85d04; padding: 8px 16px; color: #555; background: #fafafa; margin: 14px 0; }
    a { color: #e85d04; }
    pre { background: #f4f4f4; border: 1px solid #ddd; border-radius: 6px; padding: 14px; overflow-x: auto; white-space: pre-wrap; word-break: break-word; }
    code { font-family: 'Courier New', monospace; font-size: 13px; }
    sup { vertical-align: super; font-size: 0.78em; line-height: 0; }
    sub { vertical-align: sub; font-size: 0.78em; line-height: 0; }
    s, strike, del { text-decoration: line-through; }
    u { text-decoration: underline; }
    .doc-shape-container { position: relative; display: inline-block; vertical-align: middle; }
    .doc-shape-container svg { display: block; max-width: 100%; height: auto; }
    .doc-shape-text-editor { position: absolute; inset: 0; display: flex; align-items: center; justify-content: center; text-align: center; padding: 8px; pointer-events: none; }
    .doc-custom-note, .doc-interactive-note, .onenote-sticky-note { border: 1px solid #eab308; background: #fef9c3; border-radius: 6px; padding: 10px 12px; margin: 10px 0; box-shadow: 0 2px 6px rgba(0,0,0,0.08); }
    .doc-note-header { font-weight: 700; margin-bottom: 6px; padding-bottom: 4px; border-bottom: 1px solid rgba(0,0,0,0.08); }
    .doc-callout { border: 1px solid #cbd5e1; border-left: 4px solid #0284c7; background: #f0f9ff; border-radius: 6px; padding: 12px 14px; margin: 12px 0; }
    .doc-chart-container { border: 1px solid #e2e8f0; border-radius: 8px; padding: 12px; margin: 12px 0; background: #fff; }
    .doc-column-grid { display: flex; gap: 20px; margin: 12px 0; }
    .doc-col-pane { flex: 1; }
    .cols-2, [data-columns="2"] { column-count: 2; column-gap: 32px; }
    .cols-3, [data-columns="3"] { column-count: 3; column-gap: 24px; }
    .doc-page-break { border-top: 2px dashed #cbd5e1; margin: 18px 0; height: 2px; break-after: page; page-break-after: always; }
    .doc-page-header, .doc-page-footer { font-size: 12px; color: #64748b; padding: 6px 0; border-bottom: 1px solid #e2e8f0; margin-bottom: 12px; }
    .doc-page-footer { border-bottom: none; border-top: 1px solid #e2e8f0; margin-top: 16px; margin-bottom: 0; }
    @media print {
      @page { size: A4 portrait; margin: 14mm 15mm; }
      body { max-width: none; margin: 0; padding: 0; }
      pre.html-code-view, pre.md-code-view { border: none !important; background: transparent !important; padding: 0 !important; box-shadow: none !important; }
      .doc-page-break { border: none; margin: 0; height: 0; visibility: hidden; }
      img, svg, .doc-shape-container, .doc-chart-container, .doc-custom-note, .onenote-sticky-note, tr { break-inside: avoid; page-break-inside: avoid; }
    }
  `;

  // ==========================================================================
  // Document Reading & Parsing
  // ==========================================================================

  async function handleFile(file) {
    if (!file) return;
    const name = file.name;
    const ext = name.split('.').pop().toLowerCase();

    // Check if it's an image dropped into document
    if (window.DocFlow.ImageManager && window.DocFlow.ImageManager.isImageFile(file)) {
      if (window.DocFlow.currentMode === 'edit') {
        try {
          const dataUrl = await window.DocFlow.ImageManager.optimizeImage(file);
          window.DocFlow.ImageManager.insertImageIntoDocument(dataUrl, name);
          showToast(`Inserted image "${name}" into document`, 'success');
          return;
        } catch (e) {
          showToast(`Could not load image "${name}"`, 'error');
        }
      }
    }

    if (!SUPPORTED_DOC_EXTS.includes(ext)) {
      showToast(`Unsupported file type: .${ext}`, 'error');
      showToast(`Supported documents: DOCX, PDF, PPTX, XLSX, TXT, HTML, CSV, MD`, 'info');
      return;
    }

    if (file.size > 50 * 1024 * 1024) {
      showToast(`File "${name}" exceeds 50MB size limit`, 'error');
      return;
    }

    // If document is locked and protected, prompt for password/PIN before opening (c.txt Issue 1.a)
    const isLocked = window.DocFlow?.FileLockStore?.isLockedSync?.(name);
    if (isLocked) {
      window.DocFlow?.openUnlockDocModal?.({ name: file.name, fileObject: file, isLocked: true });
      return;
    }

    const existing = window.DocFlow.UI.Tabs.findByFile(name);
    if (existing) {
      window.DocFlow.UI.Tabs.switchTo(existing.id);
      showToast(`"${name}" is already open`, 'info');
      return;
    }

    // PDF files
    if (ext === 'pdf') {
      try {
        const arrayBuffer = await file.arrayBuffer();
        if (!arrayBuffer || arrayBuffer.byteLength === 0) throw new Error('File is empty');
        const tab = window.DocFlow.UI.Tabs.create(name, '', 'PDF', 'pdf');
        tab.pdfData = arrayBuffer;
        if (window.DocFlow?.PdfStore) {
          await window.DocFlow.PdfStore.set(name, arrayBuffer);
          await window.DocFlow.PdfStore.set('tab-' + tab.id, arrayBuffer);
        }
        window.DocFlow.UI.Tabs.activateTab(tab);
        if (tab._loadPromise) {
          await tab._loadPromise;
        }
        window.DocFlow.UI.Tabs.render();
        window.DocFlow.UI.Tabs.save();
        if (window.DocFlow?.Recent) {
          window.DocFlow.Recent.add({ name, type: 'PDF', mode: 'view', pdfData: arrayBuffer, size: file.size });
        }
      } catch (err) {
        console.error(err);
        if (err && err.name === 'PasswordException') {
          showToast('This PDF is password-protected and cannot be opened', 'error');
        } else {
          showToast(`Failed to open "${name}": ${(err && err.message) || 'Unknown error'}`, 'error');
        }
      }
      return;
    }

    // Editable text documents
    let content = '';
    let fileTypeLabel = ext.toUpperCase();

    try {
      showToast(`Opening "${name}"...`, 'info');

      let rawHtmlSourceMeta = null;
      let rawMdSourceMeta = null;
      if (ext === 'docx') {
        const ab = await file.arrayBuffer();
        content = await docxToHtml(ab, name);
        fileTypeLabel = 'DOCX';
      } else if (ext === 'txt') {
        const text = await file.text();
        const escapedTxt = text
          .replace(/\r\n/g, '\n')
          .replace(/\r/g, '\n')
          .replace(/&/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;')
          .replace(/\t/g, '&nbsp;&nbsp;&nbsp;&nbsp;')
          .replace(/ {2}/g, ' &nbsp;')
          .replace(/\n/g, '<br>');
        content = `<div class="docflow-imported-txt" style="white-space:pre-wrap;tab-size:4;font-family:'Courier New',Consolas,monospace;font-size:13.5px;line-height:1.65;">${escapedTxt || '<br>'}</div>`;
        fileTypeLabel = 'TXT';
      } else if (ext === 'html' || ext === 'htm') {
        const rawHtml = await file.text();
        rawHtmlSourceMeta = rawHtml;
        content = importHtmlDocumentToEditorHtml(rawHtml);
        fileTypeLabel = 'HTML';
      } else if (ext === 'csv') {
        const text = await file.text();
        content = csvToHtml(text);
        fileTypeLabel = 'CSV';
      } else if (ext === 'md' || ext === 'markdown') {
        const mdText = await file.text();
        rawMdSourceMeta = mdText;
        content = `<div class="docflow-imported-md" style="line-height:1.65;">${basicMarkdownToHtml(mdText)}</div>`;
        fileTypeLabel = 'Markdown';
      } else if (ext === 'xlsx' || ext === 'xls') {
        const ab = await file.arrayBuffer();
        content = excelToHtml(ab, name);
        fileTypeLabel = 'Excel';
      } else if (ext === 'pptx' || ext === 'ppt') {
        const ab = await file.arrayBuffer();
        content = await pptxToHtml(ab, name);
        fileTypeLabel = 'PowerPoint';
      }
    } catch (err) {
      console.error(err);
      showToast(`Failed to parse "${name}": ${err.message}`, 'error');
      return;
    }

    if (!content.trim()) content = '<p><br></p>';

    const tab = window.DocFlow.UI.Tabs.create(name, content, fileTypeLabel, 'edit');
    if (typeof rawHtmlSourceMeta === 'string') tab.rawHtmlSource = rawHtmlSourceMeta;
    if (typeof rawMdSourceMeta === 'string') tab.rawMdSource = rawMdSourceMeta;
    let parsedDocxMeta = null;
    if (ext === 'docx' && lastParsedDocxMeta) {
      parsedDocxMeta = lastParsedDocxMeta;
      lastParsedDocxMeta = null;
      if (parsedDocxMeta.docxSettings) tab.docxSettings = parsedDocxMeta.docxSettings;
      tab.layoutSettings = Object.assign({}, tab.layoutSettings || {}, { preserveImportedLayout: true });
      if (parsedDocxMeta.pageBg) {
        tab.layoutSettings.pageColor = parsedDocxMeta.pageBg;
      }
    } else if (ext !== 'docx') {
      tab.layoutSettings = Object.assign({}, tab.layoutSettings || {}, { preserveImportedLayout: true });
    }
    window.DocFlow.UI.Tabs.activateTab(tab);
    if (ext === 'md' || ext === 'markdown') {
      setTimeout(() => {
        const edEl = document.getElementById('editor');
        if (edEl) window.DocFlow?.renderMermaidDiagrams?.(edEl);
      }, 20);
    }
    if (ext === 'docx' && parsedDocxMeta?.pageBg) {
      document.getElementById('wordpageApp')?.style.setProperty('--docx-page-bg', parsedDocxMeta.pageBg);
      window.DocFlow?.syncPrintPageStyle?.();
    }
    const savedDocxSettings = (ext === 'docx' && parsedDocxMeta?.docxSettings)
      ? Object.assign({}, parsedDocxMeta.docxSettings, { config: Object.assign({}, parsedDocxMeta.docxSettings.config || {}) })
      : null;
    const savedLayoutSettings = Object.assign({}, tab.layoutSettings || {});
    if (window.DocFlow && window.DocFlow.Recent) {
      window.DocFlow.Recent.add({
        name,
        type: fileTypeLabel,
        content,
        mode: 'edit',
        size: file.size,
        docxSettings: savedDocxSettings,
        layoutSettings: savedLayoutSettings
      });
    }
    showToast(`Successfully opened "${name}"`, 'success');
  }

  // ==========================================================================
  // CSV & Excel Converters
  // ==========================================================================

  function parseCsv(text) {
    // Strip UTF-8 BOM if present
    if (text.charCodeAt(0) === 0xFEFF) {
      text = text.slice(1);
    }

    const rows = [];
    let cur = '', inQ = false, row = [];
    const flush = () => {
      row.push(cur.trim());
      cur = '';
      if (row.length > 1 || row[0] !== '') rows.push(row);
      row = [];
    };

    for (let i = 0; i < text.length; i++) {
      const ch = text[i], nx = text[i + 1];
      if (inQ) {
        if (ch === '"' && nx === '"') { cur += '"'; i++; }
        else if (ch === '"') inQ = false;
        else cur += ch;
      } else {
        if (ch === '"') inQ = true;
        else if (ch === ',') { row.push(cur.trim()); cur = ''; }
        else if (ch === '\n' || (ch === '\r' && nx === '\n')) { flush(); if (ch === '\r') i++; }
        else if (ch === '\r') { flush(); }
        else cur += ch;
      }
    }
    flush();
    return rows;
  }

  function looksLikeHeader(row) {
    if (!row || !row.length) return false;
    const cells = row.map(c => String(c).trim());
    const nonEmpty = cells.filter(c => c !== '');
    if (!nonEmpty.length) return false;
    const numeric = nonEmpty.filter(c => !isNaN(Number(c))).length;
    return (numeric / nonEmpty.length) < 0.5;
  }

  // High-Fidelity DOCX Parser (MS Word OOXML Styles, Margins, Page Size, Spacing, Images, Shapes & Anchors)
  async function docxToHtml(arrayBuffer, filename) {
    lastParsedDocxMeta = null;
    if (typeof window.JSZip === 'undefined') {
      if (window.mammoth) {
        const res = await window.mammoth.convertToHtml({ arrayBuffer });
        return res.value || '<p><br></p>';
      }
      return '<p>Document parser not loaded</p>';
    }

    try {
      const zip = await window.JSZip.loadAsync(arrayBuffer);

      // Check for DocFlow lossless package metadata + full HTML snapshot first
      const metaEntry = zip.file('word/docflow-meta.json');
      const savedHtmlEntry = zip.file('word/content.html');
      if (metaEntry && savedHtmlEntry) {
        try {
          const metaJson = JSON.parse(await metaEntry.async('string'));
          if (metaJson && metaJson.source === 'DocFlow') {
            lastParsedDocxMeta = metaJson;
            const rawSavedHtml = await savedHtmlEntry.async('string');
            if (rawSavedHtml && rawSavedHtml.trim()) {
              const docParsed = new DOMParser().parseFromString(rawSavedHtml, 'text/html');
              const root = docParsed.getElementById('docflow-content-root') || docParsed.body;
              if (root && root.innerHTML.trim()) return root.innerHTML;
            }
          }
        } catch (_) {}
      }

      const docXmlEntry = zip.file('word/document.xml');
      if (!docXmlEntry) {
        throw new Error('word/document.xml not found in package');
      }

      const xmlParser = new DOMParser();
      const localOf = (n) => n ? (n.localName || (n.nodeName ? n.nodeName.split(':').pop() : '')) : '';
      const childByLocal = (parent, name) => {
        if (!parent || !parent.childNodes) return null;
        for (let i = 0; i < parent.childNodes.length; i++) {
          const c = parent.childNodes[i];
          if (c.nodeType === 1 && localOf(c) === name) return c;
        }
        return null;
      };
      const childrenByLocal = (parent, name) => {
        const out = [];
        if (!parent || !parent.childNodes) return out;
        for (let i = 0; i < parent.childNodes.length; i++) {
          const c = parent.childNodes[i];
          if (c.nodeType === 1 && localOf(c) === name) out.push(c);
        }
        return out;
      };
      const firstByLocal = (root, name) => {
        if (!root || !root.getElementsByTagName) return null;
        const els = root.getElementsByTagName('*');
        for (let i = 0; i < els.length; i++) {
          if (localOf(els[i]) === name) return els[i];
        }
        return null;
      };
      const allByLocal = (root, name) => {
        const out = [];
        if (!root || !root.getElementsByTagName) return out;
        const els = root.getElementsByTagName('*');
        for (let i = 0; i < els.length; i++) {
          if (localOf(els[i]) === name) out.push(els[i]);
        }
        return out;
      };
      const attrLocal = (el, name) => {
        if (!el) return null;
        return el.getAttribute('w:' + name) ?? el.getAttribute('r:' + name) ?? el.getAttribute(name);
      };

      const loadRelsMap = async (relsPath) => {
        const map = {};
        const entry = zip.file(relsPath);
        if (!entry) return map;
        try {
          const relsXml = await entry.async('string');
          const relsDoc = xmlParser.parseFromString(relsXml, 'application/xml');
          allByLocal(relsDoc, 'Relationship').forEach(rel => {
            const id = rel.getAttribute('Id');
            const target = rel.getAttribute('Target') || '';
            const type = rel.getAttribute('Type') || '';
            if (id) map[id] = { target, type };
          });
        } catch (_) {}
        return map;
      };

      // Read document.xml relationships
      const relsMap = await loadRelsMap('word/_rels/document.xml.rels');

      // Extract all embedded images in word/media/
      const mediaMap = {};
      const mediaFiles = [];
      zip.forEach((p, entry) => {
        if (/^word\/media\//i.test(p)) {
          mediaFiles.push({ path: p, entry });
        }
      });

      for (const m of mediaFiles) {
        try {
          const base64 = await m.entry.async('base64');
          const ext = m.path.split('.').pop().toLowerCase();
          const mime = ext === 'png' ? 'image/png'
            : (ext === 'jpg' || ext === 'jpeg') ? 'image/jpeg'
            : ext === 'gif' ? 'image/gif'
            : ext === 'webp' ? 'image/webp'
            : ext === 'svg' ? 'image/svg+xml'
            : (ext === 'bmp' ? 'image/bmp' : 'image/png');
          const dataUrl = `data:${mime};base64,${base64}`;
          const normalizedPath = m.path.replace(/^word\//i, '');
          mediaMap[normalizedPath] = dataUrl;
          mediaMap[normalizedPath.toLowerCase()] = dataUrl;
          mediaMap[m.path] = dataUrl;
          mediaMap[m.path.toLowerCase()] = dataUrl;
          const fileName = m.path.split('/').pop();
          mediaMap[fileName] = dataUrl;
          mediaMap[fileName.toLowerCase()] = dataUrl;
        } catch (e) { }
      }

      const resolveMediaUrl = (targetPath, customRelsMap = relsMap) => {
        if (!targetPath) return null;
        const clean = targetPath.replace(/^(\.\.\/)+/, '').replace(/^word\//i, '').replace(/^\//, '');
        return mediaMap[clean] || mediaMap[clean.toLowerCase()] ||
          mediaMap[targetPath] || mediaMap[targetPath.toLowerCase()] ||
          mediaMap[clean.split('/').pop()] || mediaMap[clean.split('/').pop().toLowerCase()] || null;
      };

      // Parse word/styles.xml for docDefaults & named style inheritance
      const styleMap = {};
      let docDefaultRPr = {};
      let docDefaultPPr = {};

      const extractRPrObj = (rPrEl) => {
        const obj = {};
        if (!rPrEl) return obj;
        const rFonts = childByLocal(rPrEl, 'rFonts');
        if (rFonts) {
          const font = attrLocal(rFonts, 'ascii') || attrLocal(rFonts, 'hAnsi') || attrLocal(rFonts, 'cs');
          if (font) obj.font = font;
        }
        const sz = childByLocal(rPrEl, 'sz') || childByLocal(rPrEl, 'szCs');
        if (sz) {
          const val = parseFloat(attrLocal(sz, 'val'));
          if (!isNaN(val) && val > 0) obj.szPt = Number((val / 2).toFixed(1));
        }
        const b = childByLocal(rPrEl, 'b');
        if (b) {
          const bv = attrLocal(b, 'val');
          obj.bold = !(bv === '0' || bv === 'false');
        }
        const it = childByLocal(rPrEl, 'i');
        if (it) {
          const iv = attrLocal(it, 'val');
          obj.italic = !(iv === '0' || iv === 'false');
        }
        const u = childByLocal(rPrEl, 'u');
        if (u) {
          const uv = attrLocal(u, 'val');
          obj.underline = !(uv === 'none' || uv === '0' || uv === 'false');
        }
        const strike = childByLocal(rPrEl, 'strike') || childByLocal(rPrEl, 'dstrike');
        if (strike) {
          const sv = attrLocal(strike, 'val');
          obj.strike = !(sv === '0' || sv === 'false');
        }
        const color = childByLocal(rPrEl, 'color');
        if (color) {
          const cv = attrLocal(color, 'val');
          if (cv && cv !== 'auto') obj.color = '#' + cv.replace(/^#/, '');
        }
        const hl = childByLocal(rPrEl, 'highlight');
        if (hl) {
          const hv = attrLocal(hl, 'val');
          if (hv && hv !== 'none') obj.bg = hv;
        }
        const shd = childByLocal(rPrEl, 'shd');
        if (shd) {
          const fv = attrLocal(shd, 'fill');
          if (fv && fv !== 'auto' && fv !== 'none') obj.bg = '#' + fv.replace(/^#/, '');
        }
        const va = childByLocal(rPrEl, 'vertAlign');
        if (va) {
          const vv = attrLocal(va, 'val');
          if (vv === 'superscript' || vv === 'subscript') obj.vertAlign = vv;
        }
        const charSp = childByLocal(rPrEl, 'spacing');
        if (charSp) {
          const sv = parseFloat(attrLocal(charSp, 'val'));
          if (!isNaN(sv) && sv !== 0) obj.letterSpacingPt = Number((sv / 20).toFixed(2));
        }
        return obj;
      };

      const extractPPrObj = (pPrEl) => {
        const obj = {};
        if (!pPrEl) return obj;
        const jc = childByLocal(pPrEl, 'jc');
        if (jc) {
          const v = attrLocal(jc, 'val');
          if (v === 'center') obj.jc = 'center';
          else if (v === 'right' || v === 'end') obj.jc = 'right';
          else if (v === 'both') obj.jc = 'justify';
          else if (v === 'left' || v === 'start') obj.jc = 'left';
        }
        const sp = childByLocal(pPrEl, 'spacing');
        if (sp) {
          const line = parseFloat(attrLocal(sp, 'line'));
          const lineRule = attrLocal(sp, 'lineRule') || 'auto';
          if (!isNaN(line) && line > 0) {
            obj.lineVal = line;
            obj.lineRule = lineRule;
          }
          const before = attrLocal(sp, 'before');
          if (before !== null && before !== undefined && before !== '') {
            const bNum = parseFloat(before);
            if (!isNaN(bNum)) obj.beforePt = Number((bNum / 20).toFixed(2));
          }
          const after = attrLocal(sp, 'after');
          if (after !== null && after !== undefined && after !== '') {
            const aNum = parseFloat(after);
            if (!isNaN(aNum)) obj.afterPt = Number((aNum / 20).toFixed(2));
          }
        }
        const ind = childByLocal(pPrEl, 'ind');
        if (ind) {
          const left = attrLocal(ind, 'left') ?? attrLocal(ind, 'start');
          if (left !== null && left !== undefined && !isNaN(parseFloat(left))) {
            obj.indLeftPt = Number((parseFloat(left) / 20).toFixed(2));
          }
          const right = attrLocal(ind, 'right') ?? attrLocal(ind, 'end');
          if (right !== null && right !== undefined && !isNaN(parseFloat(right))) {
            obj.indRightPt = Number((parseFloat(right) / 20).toFixed(2));
          }
          const firstLine = attrLocal(ind, 'firstLine');
          const hanging = attrLocal(ind, 'hanging');
          if (firstLine !== null && firstLine !== undefined && !isNaN(parseFloat(firstLine))) {
            obj.textIndentPt = Number((parseFloat(firstLine) / 20).toFixed(2));
          } else if (hanging !== null && hanging !== undefined && !isNaN(parseFloat(hanging))) {
            obj.textIndentPt = -Number((parseFloat(hanging) / 20).toFixed(2));
          }
        }
        const pb = childByLocal(pPrEl, 'pageBreakBefore');
        if (pb) {
          const pbv = attrLocal(pb, 'val');
          obj.pageBreakBefore = !(pbv === '0' || pbv === 'false' || pbv === 'off');
        }
        const pBdr = childByLocal(pPrEl, 'pBdr');
        if (pBdr) {
          const bdrMap = {};
          const mapBdrSide = (sideName) => {
            const sEl = childByLocal(pBdr, sideName);
            if (!sEl) return null;
            const val = (attrLocal(sEl, 'val') || 'single').toLowerCase();
            if (val === 'none' || val === 'nil') return null;
            const szEighths = parseFloat(attrLocal(sEl, 'sz') || '6');
            const ptW = Math.max(0.75, Math.min(12, (isNaN(szEighths) ? 6 : szEighths) / 8));
            const cssKind = val === 'double' ? 'double' : (val.includes('dot') ? 'dotted' : (val.includes('dash') ? 'dashed' : 'solid'));
            const colRaw = attrLocal(sEl, 'color');
            const cssColor = (colRaw && colRaw !== 'auto') ? ('#' + colRaw.replace(/^#/, '')) : '#475569';
            return `${Number(ptW.toFixed(2))}pt ${cssKind} ${cssColor}`;
          };
          ['top', 'bottom', 'left', 'right'].forEach(side => {
            const v = mapBdrSide(side);
            if (v) bdrMap[side] = v;
          });
          if (Object.keys(bdrMap).length) obj.pBdr = bdrMap;
        }
        const shd = childByLocal(pPrEl, 'shd');
        if (shd) {
          const fv = attrLocal(shd, 'fill');
          if (fv && fv !== 'auto' && fv !== 'none') obj.pBg = '#' + fv.replace(/^#/, '');
        }
        const numPr = childByLocal(pPrEl, 'numPr');
        if (numPr) {
          const nId = attrLocal(childByLocal(numPr, 'numId'), 'val');
          const ilvl = attrLocal(childByLocal(numPr, 'ilvl'), 'val');
          if (nId && nId !== '0') {
            obj.numId = String(nId);
            obj.ilvl = parseInt(ilvl || '0', 10) || 0;
          }
        }
        const rPrInP = childByLocal(pPrEl, 'rPr');
        if (rPrInP) obj.pRunRPr = extractRPrObj(rPrInP);
        return obj;
      };

      const stylesEntry = zip.file('word/styles.xml');
      let normalStyleId = null;
      if (stylesEntry) {
        try {
          const stylesXml = await stylesEntry.async('string');
          const stylesDoc = xmlParser.parseFromString(stylesXml, 'application/xml');
          const docDefs = firstByLocal(stylesDoc, 'docDefaults');
          if (docDefs) {
            const rDef = firstByLocal(childByLocal(docDefs, 'rPrDefault'), 'rPr');
            const pDef = firstByLocal(childByLocal(docDefs, 'pPrDefault'), 'pPr');
            docDefaultRPr = extractRPrObj(rDef);
            docDefaultPPr = extractPPrObj(pDef);
          }
          allByLocal(stylesDoc, 'style').forEach(st => {
            const id = attrLocal(st, 'styleId');
            if (!id) return;
            const stType = attrLocal(st, 'type') || 'paragraph';
            const isDefault = attrLocal(st, 'default') === '1';
            const basedOn = attrLocal(childByLocal(st, 'basedOn'), 'val');
            const nameEl = childByLocal(st, 'name');
            const styleName = (attrLocal(nameEl, 'val') || '').toLowerCase();
            if (stType === 'paragraph' && (isDefault || id.toLowerCase() === 'normal' || styleName === 'normal') && !normalStyleId) {
              normalStyleId = id;
            }
            styleMap[id] = {
              id,
              type: stType,
              basedOn,
              name: styleName,
              pPr: extractPPrObj(childByLocal(st, 'pPr')),
              rPr: extractRPrObj(childByLocal(st, 'rPr'))
            };
          });
        } catch (_) {}
      }

      const resolveStyleChain = (styleId) => {
        const mergedP = Object.assign({}, docDefaultPPr);
        const mergedR = Object.assign({}, docDefaultRPr);
        if (!styleId || !styleMap[styleId]) {
          if (normalStyleId && styleMap[normalStyleId] && normalStyleId !== styleId) {
            Object.assign(mergedP, styleMap[normalStyleId].pPr || {});
            Object.assign(mergedR, styleMap[normalStyleId].rPr || {});
          }
          return { pPr: mergedP, rPr: mergedR };
        }
        const chain = [];
        const seen = new Set();
        let cur = styleMap[styleId];
        while (cur && !seen.has(cur.id)) {
          seen.add(cur.id);
          chain.unshift(cur);
          cur = cur.basedOn ? styleMap[cur.basedOn] : null;
        }
        chain.forEach(s => {
          Object.assign(mergedP, s.pPr || {});
          Object.assign(mergedR, s.rPr || {});
        });
        return { pPr: mergedP, rPr: mergedR };
      };

      // Parse word/numbering.xml for lists
      const numberingMap = {};
      const numEntry = zip.file('word/numbering.xml');
      if (numEntry) {
        try {
          const numXml = await numEntry.async('string');
          const numDoc = xmlParser.parseFromString(numXml, 'application/xml');
          const absMap = {};
          allByLocal(numDoc, 'abstractNum').forEach(an => {
            const absId = attrLocal(an, 'abstractNumId');
            if (!absId) return;
            absMap[absId] = {};
            childrenByLocal(an, 'lvl').forEach(lvl => {
              const ilvl = attrLocal(lvl, 'ilvl') || '0';
              const numFmt = attrLocal(childByLocal(lvl, 'numFmt'), 'val') || 'decimal';
              const pPrLvl = extractPPrObj(childByLocal(lvl, 'pPr'));
              absMap[absId][ilvl] = { numFmt, pPr: pPrLvl };
            });
          });
          allByLocal(numDoc, 'num').forEach(num => {
            const nId = attrLocal(num, 'numId');
            const absRef = attrLocal(childByLocal(num, 'abstractNumId'), 'val');
            if (nId && absRef && absMap[absRef]) {
              numberingMap[nId] = absMap[absRef];
            }
          });
        } catch (_) {}
      }

      // Read document.xml and parse
      const docXml = await docXmlEntry.async('string');
      const xmlDoc = xmlParser.parseFromString(docXml, 'application/xml');

      // Check for altChunk HTML import
      const altChunkNode = firstByLocal(xmlDoc, 'altChunk');
      if (altChunkNode) {
        const rId = altChunkNode.getAttribute('r:id') || altChunkNode.getAttribute('id');
        const target = relsMap[rId]?.target;
        if (target) {
          const chunkPath = target.startsWith('word/') ? target : 'word/' + target.replace(/^\//, '');
          const chunkEntry = zip.file(chunkPath);
          if (chunkEntry) {
            const rawChunkHtml = await chunkEntry.async('string');
            if (rawChunkHtml && rawChunkHtml.trim()) {
              const bodyMatch = rawChunkHtml.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
              return bodyMatch ? bodyMatch[1] : rawChunkHtml;
            }
          }
        }
      }

      const body = firstByLocal(xmlDoc, 'body');
      if (!body) throw new Error('w:body element missing in document.xml');

      // Extract Section Page Size, Exact Margins, Headers, Footers & Background Color
      const sectPrList = allByLocal(body, 'sectPr');
      const sectPr = childByLocal(body, 'sectPr') || sectPrList[sectPrList.length - 1] || null;
      let pageWmm = 210, pageHmm = 297;
      let marginsPx = null;
      let headerHtml = '', footerHtml = '', showHeader = false, showFooter = false;
      let pageBgHex = '';

      const bgNode = firstByLocal(xmlDoc, 'background');
      if (bgNode) {
        const bgC = attrLocal(bgNode, 'color');
        if (bgC && bgC !== 'auto') pageBgHex = '#' + bgC.replace(/^#/, '');
      }

      if (sectPr) {
        const pgSz = childByLocal(sectPr, 'pgSz');
        if (pgSz) {
          const wTw = parseFloat(attrLocal(pgSz, 'w'));
          const hTw = parseFloat(attrLocal(pgSz, 'h'));
          const orient = attrLocal(pgSz, 'orient');
          if (!isNaN(wTw) && wTw > 0 && !isNaN(hTw) && hTw > 0) {
            pageWmm = Number(((wTw * 25.4) / 1440).toFixed(1));
            pageHmm = Number(((hTw * 25.4) / 1440).toFixed(1));
            if (orient === 'landscape' && pageWmm < pageHmm) {
              const tmp = pageWmm; pageWmm = pageHmm; pageHmm = tmp;
            }
          }
        }
        const pgMar = childByLocal(sectPr, 'pgMar');
        if (pgMar) {
          const topTw = parseFloat(attrLocal(pgMar, 'top'));
          const bottomTw = parseFloat(attrLocal(pgMar, 'bottom'));
          const leftTw = parseFloat(attrLocal(pgMar, 'left'));
          const rightTw = parseFloat(attrLocal(pgMar, 'right'));
          const pageWPx = Math.round(pageWmm * 3.7795);
          const pageHPx = Math.round(pageHmm * 3.7795);
          let mLeft = !isNaN(leftTw) ? Math.max(0, Math.round(leftTw / 15)) : 96;
          let mRight = !isNaN(rightTw) ? Math.max(0, Math.round(rightTw / 15)) : 96;
          let mTop = !isNaN(topTw) ? Math.max(0, Math.round(topTw / 15)) : 96;
          let mBottom = !isNaN(bottomTw) ? Math.max(0, Math.round(bottomTw / 15)) : 96;
          if ((mLeft + mRight) > pageWPx * 0.75) {
            const scaleM = (pageWPx * 0.75) / (mLeft + mRight);
            mLeft = Math.round(mLeft * scaleM);
            mRight = Math.round(mRight * scaleM);
          }
          if ((mTop + mBottom) > pageHPx * 0.75) {
            const scaleV = (pageHPx * 0.75) / (mTop + mBottom);
            mTop = Math.round(mTop * scaleV);
            mBottom = Math.round(mBottom * scaleV);
          }
          marginsPx = {
            exact: true,
            top: mTop,
            bottom: mBottom,
            left: mLeft,
            right: mRight
          };
        }
      }

      const resolveDocxFontCss = (fontName) => {
        const f = String(fontName || '').trim();
        if (!f) return '';
        const low = f.toLowerCase();
        if (low === 'calibri') return "'Calibri', 'Carlito', 'Arimo', Arial, sans-serif";
        if (low === 'calibri light') return "'Calibri Light', 'Calibri', 'Carlito', 'Arimo', Arial, sans-serif";
        if (low === 'cambria') return "'Cambria', 'Caladea', Georgia, serif";
        if (low === 'arial') return "'Arial', 'Arimo', sans-serif";
        if (low === 'times new roman' || low === 'times') return "'Times New Roman', 'Tinos', Georgia, serif";
        if (low === 'segoe ui') return "'Segoe UI', 'Calibri', 'Carlito', 'Inter', sans-serif";
        return `'${escHtml(f)}', 'Carlito', sans-serif`;
      };
      const normalResolved = resolveStyleChain(normalStyleId || 'Normal');
      const resolvedDefaultFont = normalResolved.rPr.font || docDefaultRPr.font || 'Calibri';
      const resolvedDefaultFontPt = normalResolved.rPr.szPt || docDefaultRPr.szPt || 11;
      const formatLineHeightCss = (lineVal, lineRule) => {
        if (!lineVal || lineVal <= 0) return '';
        if (lineRule === 'exact' || lineRule === 'atLeast') {
          return Number((lineVal / 20).toFixed(2)) + 'pt';
        }
        return (lineVal / 240).toFixed(2);
      };
      const resolvedDefaultLineHeight = formatLineHeightCss(normalResolved.pPr.lineVal, normalResolved.pPr.lineRule) || '1.0';
      const resolvedDefaultParaAfterPt = (normalResolved.pPr.afterPt !== undefined) ? normalResolved.pPr.afterPt : 0;

      const rPrToCss = (rPrObj, baseRPr = null) => {
        const m = Object.assign({}, baseRPr || {}, rPrObj || {});
        const styles = [];
        if (m.font) styles.push(`font-family: ${resolveDocxFontCss(m.font)};`);
        if (m.szPt) styles.push(`font-size: ${m.szPt}pt;`);
        if (m.bold) styles.push('font-weight: bold;');
        if (m.italic) styles.push('font-style: italic;');
        if (m.underline && m.strike) styles.push('text-decoration: underline line-through;');
        else if (m.underline) styles.push('text-decoration: underline;');
        else if (m.strike) styles.push('text-decoration: line-through;');
        if (m.color) styles.push(`color: ${m.color};`);
        if (m.bg) styles.push(`background-color: ${m.bg};`);
        if (m.vertAlign === 'superscript') styles.push('vertical-align: super; font-size: 0.78em;');
        else if (m.vertAlign === 'subscript') styles.push('vertical-align: sub; font-size: 0.78em;');
        if (m.letterSpacingPt) styles.push(`letter-spacing: ${m.letterSpacingPt}pt;`);
        return styles.join(' ');
      };

      const maxBodyPx = Math.max(240, Math.round((pageWmm * 3.7795) - (marginsPx?.left || 96) - (marginsPx?.right || 96)));
      const maxBodyPt = Math.max(180, Math.round(maxBodyPx * 0.75));
      const maxLeftHangPt = Math.max(0, Math.round((marginsPx?.left ?? 96) * 0.75) - 6);
      const maxRightHangPt = Math.max(0, Math.round((marginsPx?.right ?? 96) * 0.75) - 6);

      const pPrToCss = (pPrObj, isTableCell = false) => {
        const styles = [];
        if (pPrObj.jc) styles.push(`text-align: ${pPrObj.jc};`);
        const lineCss = formatLineHeightCss(pPrObj.lineVal, pPrObj.lineRule);
        if (lineCss) styles.push(`line-height: ${lineCss};`);
        const beforePt = (pPrObj.beforePt !== undefined) ? pPrObj.beforePt : 0;
        const afterPt = (pPrObj.afterPt !== undefined)
          ? pPrObj.afterPt
          : (isTableCell ? 0 : resolvedDefaultParaAfterPt);
        styles.push(`margin-top: ${beforePt}pt;`);
        styles.push(`margin-bottom: ${afterPt}pt;`);
        if (!pPrObj.numId) {
          const clampedLeft = pPrObj.indLeftPt
            ? Math.max(isTableCell ? 0 : -maxLeftHangPt, Math.min(maxBodyPt * 0.75, pPrObj.indLeftPt))
            : 0;
          if (clampedLeft) styles.push(`margin-left: ${clampedLeft}pt;`);
          if (pPrObj.textIndentPt) {
            let clampedIndent = pPrObj.textIndentPt;
            const effectiveLineStart = clampedLeft + clampedIndent;
            const minAllowed = isTableCell ? 0 : -maxLeftHangPt;
            if (effectiveLineStart < minAllowed) {
              clampedIndent = Number((minAllowed - clampedLeft).toFixed(2));
            }
            if (clampedIndent) styles.push(`text-indent: ${clampedIndent}pt;`);
          }
        }
        if (pPrObj.indRightPt) {
          const clampedRight = Math.max(isTableCell ? 0 : -maxRightHangPt, Math.min(maxBodyPt * 0.75, pPrObj.indRightPt));
          if (clampedRight) styles.push(`margin-right: ${clampedRight}pt;`);
        }
        if (pPrObj.pBdr) {
          if (pPrObj.pBdr.top) styles.push(`border-top: ${pPrObj.pBdr.top};`);
          if (pPrObj.pBdr.bottom) styles.push(`border-bottom: ${pPrObj.pBdr.bottom}; padding-bottom: 2pt;`);
          if (pPrObj.pBdr.left) styles.push(`border-left: ${pPrObj.pBdr.left}; padding-left: 4pt;`);
          if (pPrObj.pBdr.right) styles.push(`border-right: ${pPrObj.pBdr.right}; padding-right: 4pt;`);
        }
        if (pPrObj.pBg) styles.push(`background-color: ${pPrObj.pBg};`);
        return styles.join(' ');
      };

      const renderRunTextAndMedia = (rNode, inheritedRPr, activeRelsMap, floatingOut) => {
        let out = '';
        let rStyleId = null;
        const rPrEl = childByLocal(rNode, 'rPr');
        if (rPrEl) {
          rStyleId = attrLocal(childByLocal(rPrEl, 'rStyle'), 'val');
        }
        const charStyleRPr = rStyleId && styleMap[rStyleId] ? styleMap[rStyleId].rPr : {};
        const inlineRPr = extractRPrObj(rPrEl);
        const finalRPr = Object.assign({}, inheritedRPr, charStyleRPr, inlineRPr);
        const rCss = rPrToCss(finalRPr);

        const handleSubNode = (sub) => {
          if (!sub || sub.nodeType !== 1) return;
          const sName = localOf(sub);
          if (sName === 'AlternateContent') {
            const choice = childByLocal(sub, 'Choice') || childByLocal(sub, 'Fallback');
            if (choice) Array.from(choice.childNodes).forEach(handleSubNode);
            return;
          }
          if (sName === 't' || sName === 'delText') {
            const rawTxt = sub.textContent || '';
            if (rawTxt) {
              const safeTxt = escHtml(rawTxt).replace(/  /g, ' &nbsp;');
              out += rCss ? `<span style="${rCss}">${safeTxt}</span>` : safeTxt;
            }
          } else if (sName === 'tab') {
            out += '<span style="white-space:pre;">\t</span>';
          } else if (sName === 'br' || sName === 'cr') {
            const brType = attrLocal(sub, 'type');
            if (brType === 'page') {
              out += '<!--DF_PAGE_BREAK-->';
            } else {
              out += '<br>';
            }
          } else if (sName === 'drawing') {
            const anchor = childByLocal(sub, 'anchor');
            const inline = childByLocal(sub, 'inline');
            const box = anchor || inline;
            const extEl = box ? (childByLocal(box, 'extent') || firstByLocal(box, 'ext')) : firstByLocal(sub, 'extent');
            const cx = extEl ? parseInt(extEl.getAttribute('cx'), 10) : NaN;
            const cy = extEl ? parseInt(extEl.getAttribute('cy'), 10) : NaN;
            const wPx = (!isNaN(cx) && cx > 0) ? Math.max(8, Math.round(cx / 9525)) : null;
            const hPx = (!isNaN(cy) && cy > 0) ? Math.max(8, Math.round(cy / 9525)) : null;

            let clampedW = wPx;
            let clampedH = hPx;
            if (clampedW && clampedW > maxBodyPx) {
              if (clampedH) clampedH = Math.max(8, Math.round(clampedH * (maxBodyPx / clampedW)));
              clampedW = maxBodyPx;
            }
            let wrapMode = 'inline';
            let posCss = '';
            if (anchor) {
              const behindDoc = anchor.getAttribute('behindDoc') === '1';
              const wrapNone = childByLocal(anchor, 'wrapNone');
              const wrapTopBot = childByLocal(anchor, 'wrapTopAndBottom');
              const wrapSq = childByLocal(anchor, 'wrapSquare') || childByLocal(anchor, 'wrapTight') || childByLocal(anchor, 'wrapThrough');
              const posH = childByLocal(anchor, 'positionH');
              const posV = childByLocal(anchor, 'positionV');
              const hRel = posH?.getAttribute('relativeFrom') || 'column';
              const vRel = posV?.getAttribute('relativeFrom') || 'paragraph';
              const hAlign = childByLocal(posH, 'align')?.textContent?.trim();
              const hOffRaw = childByLocal(posH, 'posOffset')?.textContent?.trim();
              const vOffRaw = childByLocal(posV, 'posOffset')?.textContent?.trim();

              if (wrapNone) {
                wrapMode = behindDoc ? 'behind' : 'front';
                let leftPx = hOffRaw ? Math.round(parseInt(hOffRaw, 10) / 9525) : 0;
                let topPx = vOffRaw ? Math.round(parseInt(vOffRaw, 10) / 9525) : 0;
                if (hRel === 'page' && marginsPx) leftPx = leftPx - marginsPx.left;
                if (vRel === 'page' && marginsPx) topPx = Math.max(0, topPx - marginsPx.top);
                if (hAlign === 'center') leftPx = Math.round((maxBodyPx - (clampedW || 160)) / 2);
                leftPx = Math.max(0, Math.min(Math.max(0, maxBodyPx - (clampedW || 24)), leftPx));
                posCss = `position:absolute;left:${leftPx}px;top:${topPx}px;z-index:${behindDoc ? 1 : 30};margin:0;`;
              } else if (wrapTopBot) {
                wrapMode = 'center';
                posCss = 'display:block;margin:6pt auto;float:none;clear:both;';
              } else if (wrapSq) {
                const hOffPx = hOffRaw ? Math.round(parseInt(hOffRaw, 10) / 9525) : 0;
                if (hAlign === 'right' || hOffPx > 200) {
                  wrapMode = 'right';
                  posCss = 'float:right;margin:0 0 6pt 12pt;';
                } else {
                  wrapMode = 'left';
                  posCss = 'float:left;margin:0 12pt 6pt 0;';
                }
              }
            }

            const blip = firstByLocal(sub, 'blip');
            const wsp = firstByLocal(sub, 'wsp');
            if (blip) {
              const embedId = blip.getAttribute('r:embed') || blip.getAttribute('embed') || blip.getAttribute('r:link');
              const relTarget = embedId ? activeRelsMap[embedId]?.target : null;
              const imgUrl = resolveMediaUrl(relTarget, activeRelsMap);
              if (imgUrl) {
                const sizeCss = `${clampedW ? `width:${clampedW}px;` : ''}${clampedH ? `height:${clampedH}px;` : 'height:auto;'}max-width:100%;`;
                const baseCss = wrapMode === 'inline'
                  ? `display:inline-block;vertical-align:middle;margin:0;`
                  : posCss;
                const tagHtml = `<img src="${imgUrl}" alt="Embedded image" style="${sizeCss}${baseCss}" draggable="${anchor && wrapMode !== 'left' && wrapMode !== 'right' && wrapMode !== 'center' ? 'false' : 'true'}" data-wrap="${wrapMode}" data-align="${wrapMode}">`;
                if (floatingOut && (wrapMode === 'behind' || wrapMode === 'front')) floatingOut.push(tagHtml);
                else out += tagHtml;
              }
            } else if (wsp) {
              const prst = firstByLocal(wsp, 'prstGeom')?.getAttribute('prst') || 'rect';
              const srgb = firstByLocal(childByLocal(wsp, 'spPr'), 'srgbClr')?.getAttribute('val');
              const lnEl = childByLocal(childByLocal(wsp, 'spPr'), 'ln');
              const lnClr = firstByLocal(lnEl, 'srgbClr')?.getAttribute('val');
              const lnWAttr = lnEl ? parseInt(lnEl.getAttribute('w'), 10) : NaN;
              const lnPt = (!isNaN(lnWAttr) && lnWAttr > 0) ? Math.max(0.75, Math.min(12, Number((lnWAttr / 12700).toFixed(2)))) : 1.5;
              const fillColor = srgb ? '#' + srgb : '#e85d04';
              const strokeColor = lnClr ? '#' + lnClr : (srgb ? '#' + srgb : '#64748b');
              if (prst === 'line' || /connector/i.test(prst) || (clampedW && clampedW >= 40 && (isNaN(cy) || cy <= 76200))) {
                const wRule = clampedW ? (clampedW >= maxBodyPx * 0.85 ? '100%' : `${clampedW}px`) : '100%';
                out += `<hr style="border:none;border-top:${lnPt}pt solid ${strokeColor};margin:4pt 0;width:${wRule};max-width:100%;">`;
                return;
              }
              const shapeType = prst === 'ellipse' ? 'circle' : (prst === 'roundRect' ? 'rounded-rect' : (prst === 'triangle' ? 'triangle' : (prst.includes('star') ? 'star' : 'rectangle')));
              const sw = clampedW || 120;
              const sh = clampedH || 80;
              const shapeId = 'shape_imp_' + Math.random().toString(36).slice(2, 8);
              const txbxPs = allByLocal(wsp, 'txbxContent').length ? allByLocal(firstByLocal(wsp, 'txbxContent'), 'p') : [];
              let boxTxt = '';
              txbxPs.forEach(tp => {
                const ts = allByLocal(tp, 't').map(x => escHtml(x.textContent || '')).join('');
                if (ts) boxTxt += (boxTxt ? '<br>' : '') + ts;
              });
              const svgShape = shapeType === 'circle'
                ? `<ellipse cx="${sw / 2}" cy="${sh / 2}" rx="${Math.max(2, sw / 2 - 2)}" ry="${Math.max(2, sh / 2 - 2)}" fill="${fillColor}" stroke="${strokeColor}" stroke-width="2"/>`
                : `<rect x="2" y="2" width="${Math.max(4, sw - 4)}" height="${Math.max(4, sh - 4)}" rx="${shapeType === 'rounded-rect' ? 12 : 2}" fill="${fillColor}" stroke="${strokeColor}" stroke-width="2"/>`;
              const shapeCss = wrapMode === 'inline'
                ? `width:${sw}px;height:${sh}px;display:inline-block;position:relative;vertical-align:middle;margin:0 4px 0 0;`
                : `width:${sw}px;height:${sh}px;${posCss}`;
              const shapeHtml = `<div class="doc-shape-container" id="${shapeId}" data-shape="${shapeType}" data-fill="${fillColor}" data-stroke="${strokeColor}" data-wrap="${wrapMode}" data-align="${wrapMode}" contenteditable="false" style="${shapeCss}"><svg class="doc-shape-svg" width="100%" height="100%" viewBox="0 0 ${sw} ${sh}" preserveAspectRatio="none" style="display:block;overflow:visible;">${svgShape}</svg>${boxTxt ? `<div class="doc-shape-text-editor" contenteditable="true">${boxTxt}</div>` : ''}</div>`;
              if (floatingOut && (wrapMode === 'behind' || wrapMode === 'front')) floatingOut.push(shapeHtml);
              else out += shapeHtml;
            }
          } else if (sName === 'pict') {
            const imgData = firstByLocal(sub, 'imagedata');
            if (imgData) {
              const embedId = imgData.getAttribute('r:id') || imgData.getAttribute('r:embed') || imgData.getAttribute('id');
              const relTarget = embedId ? activeRelsMap[embedId]?.target : null;
              const imgUrl = resolveMediaUrl(relTarget, activeRelsMap);
              if (imgUrl) {
                const vShape = firstByLocal(sub, 'shape');
                const vStyle = vShape?.getAttribute('style') || '';
                const wMatch = vStyle.match(/width\s*:\s*([\d.]+)(pt|px|in|cm|mm)/i);
                const hMatch = vStyle.match(/height\s*:\s*([\d.]+)(pt|px|in|cm|mm)/i);
                const sizeCss = `${wMatch ? `width:${wMatch[1]}${wMatch[2]};` : ''}${hMatch ? `height:${hMatch[1]}${hMatch[2]};` : 'height:auto;'}max-width:100%;display:inline-block;margin:0;`;
                out += `<img src="${imgUrl}" alt="Embedded image" style="${sizeCss}" draggable="true" data-wrap="inline">`;
              }
            } else {
              const vRect = firstByLocal(sub, 'rect');
              const vLine = firstByLocal(sub, 'line');
              if (vRect && (vRect.getAttribute('o:hr') === 't' || vRect.getAttribute('hr') === 't' || /height\s*:\s*[0-6](?:\.\d+)?(pt|px)/i.test(vRect.getAttribute('style') || ''))) {
                const hrColor = vRect.getAttribute('fillcolor') || vRect.getAttribute('strokecolor') || '#94a3b8';
                const vSt = vRect.getAttribute('style') || '';
                const hMatch = vSt.match(/height\s*:\s*([\d.]+)(pt|px)/i);
                const hVal = hMatch ? `${hMatch[1]}${hMatch[2]}` : '1.5pt';
                const hrPct = vRect.getAttribute('o:hrpct') || vRect.getAttribute('hrpct');
                const wCss = hrPct ? `${Math.max(5, Math.min(100, Math.round(parseFloat(hrPct) / 10)))}%` : '100%';
                out += `<hr style="border:none;border-top:${hVal} solid ${escHtml(hrColor)};margin:4pt 0;width:${wCss};max-width:100%;">`;
              } else if (vLine) {
                const lCol = vLine.getAttribute('strokecolor') || '#475569';
                const lWeight = vLine.getAttribute('strokeweight') || '1pt';
                const dashStyle = firstByLocal(vLine, 'stroke')?.getAttribute('dashstyle');
                const bStyle = dashStyle === 'dot' ? 'dotted' : (dashStyle && dashStyle !== 'solid' ? 'dashed' : 'solid');
                out += `<hr style="border:none;border-top:${escHtml(lWeight)} ${bStyle} ${escHtml(lCol)};margin:4pt 0;width:100%;">`;
              }
            }
          }
        };
        Array.from(rNode.childNodes).forEach(handleSubNode);
        return out;
      };

      const renderParagraphNode = (pNode, activeRelsMap, isTableCell = false, floatingOut = null) => {
        const pPrEl = childByLocal(pNode, 'pPr');
        const pStyleId = attrLocal(childByLocal(pPrEl, 'pStyle'), 'val');
        const inherited = resolveStyleChain(pStyleId || (isTableCell ? null : normalStyleId));
        const inlinePPr = extractPPrObj(pPrEl);
        const mergedPPr = Object.assign({}, inherited.pPr, inlinePPr);
        const mergedRPr = Object.assign({}, inherited.rPr, inlinePPr.pRunRPr || {});
        if (isTableCell && inlinePPr.afterPt === undefined && (!pStyleId || !styleMap[pStyleId])) {
          mergedPPr.afterPt = 0;
        }

        let tag = 'p';
        if (pStyleId && styleMap[pStyleId]) {
          const sName = styleMap[pStyleId].name || pStyleId.toLowerCase();
          if (sName.includes('heading 1') || pStyleId.toLowerCase() === 'heading1' || pStyleId === '1') tag = 'h1';
          else if (sName.includes('heading 2') || pStyleId.toLowerCase() === 'heading2' || pStyleId === '2') tag = 'h2';
          else if (sName.includes('heading 3') || pStyleId.toLowerCase() === 'heading3' || pStyleId === '3') tag = 'h3';
          else if (sName.includes('heading 4') || pStyleId.toLowerCase() === 'heading4' || pStyleId === '4') tag = 'h4';
          else if (sName === 'title') tag = 'h1';
        } else if (pStyleId) {
          const sVal = pStyleId.toLowerCase();
          if (sVal.includes('heading 1') || sVal === 'heading1' || sVal === '1') tag = 'h1';
          else if (sVal.includes('heading 2') || sVal === 'heading2' || sVal === '2') tag = 'h2';
          else if (sVal.includes('heading 3') || sVal === 'heading3' || sVal === '3') tag = 'h3';
          else if (sVal.includes('heading 4') || sVal === 'heading4' || sVal === '4') tag = 'h4';
        }

        let inner = '';
        const handlePChild = (child) => {
          if (!child || child.nodeType !== 1) return;
          const cName = localOf(child);
          if (cName === 'AlternateContent') {
            const choice = childByLocal(child, 'Choice') || childByLocal(child, 'Fallback');
            if (choice) Array.from(choice.childNodes).forEach(handlePChild);
            return;
          }
          if (cName === 'r') {
            inner += renderRunTextAndMedia(child, mergedRPr, activeRelsMap, floatingOut);
          } else if (cName === 'hyperlink') {
            const rId = attrLocal(child, 'id');
            const targetUrl = (rId && activeRelsMap[rId]) ? activeRelsMap[rId].target : '#';
            let linkInner = '';
            childrenByLocal(child, 'r').forEach(rNode => {
              linkInner += renderRunTextAndMedia(rNode, mergedRPr, activeRelsMap, floatingOut);
            });
            inner += `<a href="${escHtml(targetUrl)}" target="_blank" rel="noopener">${linkInner || escHtml(targetUrl)}</a>`;
          } else if (cName === 'ins' || cName === 'sdt') {
            const bodyNodes = cName === 'sdt' ? (childByLocal(child, 'sdtContent')?.childNodes || []) : child.childNodes;
            Array.from(bodyNodes).forEach(handlePChild);
          }
        };
        Array.from(pNode.childNodes).forEach(handlePChild);

        const css = pPrToCss(mergedPPr, isTableCell);
        let preHtml = '';
        if (mergedPPr.pageBreakBefore && !isTableCell) {
          preHtml += '<div class="doc-page-break" contenteditable="false"><div class="doc-page-break-line">Page Break</div></div>';
        }

        const appendCss = (baseCss, extraCss) => {
          if (!extraCss) return baseCss || '';
          return baseCss ? `${baseCss} ${extraCss}` : extraCss;
        };
        const emptySpacerExtraCss = (mergedRPr.szPt ? `font-size: ${mergedRPr.szPt}pt;` : '') + (mergedRPr.font ? ` font-family: '${escHtml(mergedRPr.font)}', sans-serif;` : '');

        if (inner.includes('<!--DF_PAGE_BREAK-->')) {
          const segs = inner.split('<!--DF_PAGE_BREAK-->');
          const partsHtml = [];
          segs.forEach((seg, sIdx) => {
            if (sIdx > 0 && !isTableCell) {
              partsHtml.push('<div class="doc-page-break" contenteditable="false"><div class="doc-page-break-line">Page Break</div></div>');
            }
            if (seg.trim()) {
              partsHtml.push(mergedPPr.numId
                ? `<li style="${css}">${seg}</li>`
                : `<${tag}${css ? ` style="${css}"` : ''}>${seg}</${tag}>`);
            }
          });
          if (!partsHtml.length) {
            const segCss = appendCss(css, emptySpacerExtraCss.trim());
            partsHtml.push(`<${tag}${segCss ? ` style="${segCss}"` : ''}><br></${tag}>`);
          }
          return { html: partsHtml.join(''), preHtml, numId: mergedPPr.numId || null, ilvl: mergedPPr.ilvl || 0 };
        }

        const isParaEmpty = !inner.trim();
        if (isParaEmpty && mergedPPr.pBdr && (mergedPPr.pBdr.bottom || mergedPPr.pBdr.top) && !mergedPPr.numId) {
          const bSpec = mergedPPr.pBdr.bottom || mergedPPr.pBdr.top;
          const bTopPt = mergedPPr.beforePt !== undefined ? mergedPPr.beforePt : 3;
          const bBotPt = mergedPPr.afterPt !== undefined ? mergedPPr.afterPt : 3;
          return { html: `<hr style="border:none;border-top:${bSpec};margin:${bTopPt}pt 0 ${bBotPt}pt 0;width:100%;">`, preHtml, numId: null, ilvl: 0 };
        }
        if (isParaEmpty) inner = '<br>';
        const finalParaCss = isParaEmpty ? appendCss(css, emptySpacerExtraCss.trim()) : css;
        if (mergedPPr.numId) {
          return { html: `<li style="${finalParaCss}">${inner}</li>`, preHtml, numId: mergedPPr.numId, ilvl: mergedPPr.ilvl || 0 };
        }
        return { html: `<${tag}${finalParaCss ? ` style="${finalParaCss}"` : ''}>${inner}</${tag}>`, preHtml, numId: null, ilvl: 0 };
      };

      const renderBlockList = (nodesList, activeRelsMap, floatingOut = null) => {
        let htmlOut = '';
        let hasEmittedContent = false;
        let activeList = null; // { numId, tag }
        const closeActiveList = () => {
          if (activeList) {
            htmlOut += `</${activeList.tag}>`;
            activeList = null;
          }
        };

        nodesList.forEach((node) => {
          if (!node || node.nodeType !== 1) return;
          const localName = localOf(node);

          if (localName === 'p') {
            const res = renderParagraphNode(node, activeRelsMap, false, floatingOut);
            if (res.numId) {
              const lvlInfo = numberingMap[res.numId]?.[String(res.ilvl)] || numberingMap[res.numId]?.['0'] || null;
              const listTag = (lvlInfo && lvlInfo.numFmt === 'bullet') ? 'ul' : 'ol';
              if (res.preHtml && hasEmittedContent) {
                closeActiveList();
                htmlOut += res.preHtml;
              }
              if (!activeList || activeList.tag !== listTag || activeList.numId !== res.numId) {
                closeActiveList();
                const padLeft = Math.max(18, 22 + (res.ilvl * 18));
                htmlOut += `<${listTag} style="margin:0 0 ${resolvedDefaultParaAfterPt}pt 0;padding-left:${padLeft}pt;">`;
                activeList = { numId: res.numId, tag: listTag };
              }
              htmlOut += res.html;
              hasEmittedContent = true;
            } else {
              closeActiveList();
              if (res.preHtml && hasEmittedContent) {
                htmlOut += res.preHtml;
              }
              htmlOut += res.html;
              hasEmittedContent = true;
            }
          } else if (localName === 'tbl') {
            hasEmittedContent = true;
            closeActiveList();
            const tblPr = childByLocal(node, 'tblPr');
            const tblWEl = tblPr ? childByLocal(tblPr, 'tblW') : null;
            const tblIndEl = tblPr ? childByLocal(tblPr, 'tblInd') : null;
            const gridEl = childByLocal(node, 'tblGrid');
            const gridCols = gridEl ? childrenByLocal(gridEl, 'gridCol').map(gc => Math.max(1, parseInt(attrLocal(gc, 'w') || '0', 10))).filter(n => !isNaN(n)) : [];
            const gridTotalPt = gridCols.length ? Math.round(gridCols.reduce((a, b) => a + b, 0) / 20) : 0;

            let tblIndPt = 0;
            if (tblIndEl) {
              const indW = parseInt(attrLocal(tblIndEl, 'w'), 10);
              if (!isNaN(indW) && indW > 0) tblIndPt = Math.min(Math.round(maxBodyPt * 0.4), Math.round(indW / 20));
            }
            const availTblPt = Math.max(120, maxBodyPt - tblIndPt);

            let tblWidthCss = 'width:100%;max-width:100%;table-layout:fixed;';
            if (tblWEl) {
              const wVal = parseInt(attrLocal(tblWEl, 'w'), 10);
              const wType = attrLocal(tblWEl, 'type') || 'dxa';
              if (wType === 'pct' && !isNaN(wVal) && wVal > 0) {
                tblWidthCss = `width:${Math.min(100, Math.round(wVal / 50))}%;max-width:100%;table-layout:fixed;`;
              } else if (wType === 'dxa' && !isNaN(wVal) && wVal > 0) {
                const rawPt = Math.round(wVal / 20);
                if (rawPt >= availTblPt * 0.92) {
                  tblWidthCss = `width:100%;max-width:100%;table-layout:fixed;`;
                } else {
                  tblWidthCss = `width:${rawPt}pt;max-width:100%;table-layout:fixed;`;
                }
              }
            } else if (gridTotalPt > availTblPt) {
              tblWidthCss = 'width:100%;max-width:100%;table-layout:fixed;';
            }
            const tblMarginCss = tblIndPt > 0 ? `margin:0 0 6pt ${tblIndPt}pt;` : 'margin:0 0 6pt 0;';
            let colGroupHtml = '';
            if (gridCols.length) {
              const sumCols = gridCols.reduce((a, b) => a + b, 0) || 1;
              colGroupHtml = '<colgroup>' + gridCols.map(cw => `<col style="width:${Number(((cw / sumCols) * 100).toFixed(2))}%;">`).join('') + '</colgroup>';
            }
            let tblHtml = `<table class="doc-table" style="border-collapse:collapse;box-sizing:border-box;${tblWidthCss}${tblMarginCss}">${colGroupHtml}<tbody>`;
            childrenByLocal(node, 'tr').forEach(tr => {
              const trPr = childByLocal(tr, 'trPr');
              const trH = trPr ? childByLocal(trPr, 'trHeight') : null;
              const trHVal = trH ? parseInt(attrLocal(trH, 'val'), 10) : NaN;
              const trStyle = (!isNaN(trHVal) && trHVal > 0) ? ` style="height:${Math.round(trHVal / 20)}pt;"` : '';
              tblHtml += `<tr${trStyle}>`;
              childrenByLocal(tr, 'tc').forEach(tc => {
                const tcPr = childByLocal(tc, 'tcPr');
                let cellStyle = 'border:1px solid #cbd5e1;padding:3pt 5pt;vertical-align:top;box-sizing:border-box;word-break:break-word;overflow-wrap:anywhere;';
                let colspanAttr = '';
                if (tcPr) {
                  const shd = childByLocal(tcPr, 'shd');
                  if (shd) {
                    const fill = attrLocal(shd, 'fill');
                    if (fill && fill !== 'auto' && fill !== 'none') cellStyle += `background-color:#${fill.replace(/^#/, '')};`;
                  }
                  if (!gridCols.length) {
                    const tcW = childByLocal(tcPr, 'tcW');
                    if (tcW) {
                      const wVal = parseInt(attrLocal(tcW, 'w'), 10);
                      const wType = attrLocal(tcW, 'type') || 'dxa';
                      if (wType === 'dxa' && !isNaN(wVal) && wVal > 0) {
                        const cPt = Math.min(availTblPt, Math.round(wVal / 20));
                        cellStyle += `width:${cPt}pt;max-width:100%;`;
                      }
                    }
                  }
                  const vAlign = attrLocal(childByLocal(tcPr, 'vAlign'), 'val');
                  if (vAlign === 'center') cellStyle += 'vertical-align:middle;';
                  else if (vAlign === 'bottom') cellStyle += 'vertical-align:bottom;';
                  const gridSpan = attrLocal(childByLocal(tcPr, 'gridSpan'), 'val');
                  if (gridSpan && parseInt(gridSpan, 10) > 1) colspanAttr = ` colspan="${parseInt(gridSpan, 10)}"`;
                }

                let cellContent = '';
                childrenByLocal(tc, 'p').forEach(cp => {
                  cellContent += renderParagraphNode(cp, activeRelsMap, true, null).html;
                });
                tblHtml += `<td${colspanAttr} style="${cellStyle}">${cellContent || '<p style="margin:0;"><br></p>'}</td>`;
              });
              tblHtml += '</tr>';
            });
            tblHtml += '</tbody></table>';
            htmlOut += tblHtml;
          } else if (localName === 'sdt') {
            const sdtContent = childByLocal(node, 'sdtContent');
            if (sdtContent) {
              closeActiveList();
              htmlOut += renderBlockList(Array.from(sdtContent.childNodes), activeRelsMap, floatingOut);
            }
          }
        });

        closeActiveList();
        return htmlOut;
      };

      // Parse Headers & Footers referenced by sectPr
      if (sectPr) {
        const readHeaderFooterTarget = async (refName) => {
          const refs = childrenByLocal(sectPr, refName);
          const preferred = refs.find(r => attrLocal(r, 'type') === 'default') || refs[0];
          if (!preferred) return '';
          const rId = attrLocal(preferred, 'id');
          const relTarget = rId ? relsMap[rId]?.target : null;
          if (!relTarget) return '';
          const fullPath = relTarget.startsWith('word/') ? relTarget : 'word/' + relTarget.replace(/^\//, '');
          const hfEntry = zip.file(fullPath);
          if (!hfEntry) return '';
          const hfRelsPath = fullPath.replace(/^word\/([^/]+)$/, 'word/_rels/$1.rels');
          const hfRelsMap = await loadRelsMap(hfRelsPath);
          const hfXml = await hfEntry.async('string');
          const hfDoc = xmlParser.parseFromString(hfXml, 'application/xml');
          const hfRoot = firstByLocal(hfDoc, 'hdr') || firstByLocal(hfDoc, 'ftr') || hfDoc.documentElement;
          const hfHtml = renderBlockList(Array.from(hfRoot?.childNodes || []), hfRelsMap, null);
          const probeDiv = document.createElement('div');
          probeDiv.innerHTML = hfHtml;
          return probeDiv.textContent.trim() || probeDiv.querySelector('img, svg') ? hfHtml : '';
        };
        headerHtml = await readHeaderFooterTarget('headerReference');
        footerHtml = await readHeaderFooterTarget('footerReference');
        showHeader = !!headerHtml;
        showFooter = !!footerHtml;
      }

      const floatingNodes = [];
      let resultHtml = renderBlockList(Array.from(body.childNodes), relsMap, floatingNodes);
      if (floatingNodes.length) {
        resultHtml = floatingNodes.join('') + resultHtml;
      }

      lastParsedDocxMeta = {
        source: 'ExternalDocx',
        pageBg: pageBgHex || '',
        docxSettings: {
          showHeader,
          showFooter,
          header: headerHtml,
          footer: footerHtml,
          marginsPx,
          hasExactMargins: !!marginsPx,
          hasImportedDefaults: true,
          defaultParaAfterPt: resolvedDefaultParaAfterPt,
          config: {
            pageW: pageWmm,
            pageH: pageHmm,
            fullSize: false,
            defaultFont: resolvedDefaultFont,
            defaultFontSize: resolvedDefaultFontPt,
            defaultLineHeight: resolvedDefaultLineHeight
          }
        }
      };

      if (resultHtml.trim()) return resultHtml;
      throw new Error('Parsed document yielded empty body');
    } catch (err) {
      console.warn('DocFlow custom DOCX parser fallback to Mammoth:', err);
      if (window.mammoth) {
        const options = {
          convertImage: window.mammoth.images.imgElement(image => {
            return image.read("base64").then(imageBuffer => ({
              src: "data:" + image.contentType + ";base64," + imageBuffer
            }));
          }),
          styleMap: [
            "p[style-name='Title'] => h1:fresh",
            "p[style-name='Heading 1'] => h1:fresh",
            "p[style-name='Heading 2'] => h2:fresh",
            "p[style-name='Heading 3'] => h3:fresh"
          ]
        };
        const result = await window.mammoth.convertToHtml({ arrayBuffer }, options);
        return result.value || '<p><br></p>';
      }
      return `<p>Could not render "${escHtml(filename)}": ${escHtml(err.message)}</p>`;
    }
  }

  function csvToHtml(text) {
    const rows = parseCsv(text);
    if (!rows.length) return '<p>Empty CSV file</p>';
    const cols = rows[0].length;
    let html = `<div class="excel-spreadsheet-container">`;
    html += `
      <div class="excel-formula-bar">
        <span class="excel-fx-badge">fx</span>
        <input type="text" class="excel-formula-input" placeholder="Select cell to view/edit value">
      </div>
      <div class="excel-sheet-viewport">
        <table class="excel-grid-table">
    `;
    html += '<thead><tr><th class="excel-corner" contenteditable="false"></th>';
    for (let c = 0; c < cols; c++) {
      html += `<th class="excel-col-hdr" contenteditable="false">${getExcelColLetter(c)}</th>`;
    }
    html += '</tr></thead><tbody>';
    rows.forEach((r, rIdx) => {
      html += `<tr><th class="excel-row-hdr" contenteditable="false">${rIdx + 1}</th>`;
      for (let c = 0; c < cols; c++) {
        const val = r[c] !== undefined ? r[c] : '';
        html += `<td contenteditable="true">${escHtml(val)}</td>`;
      }
      html += '</tr>';
    });
    html += '</tbody></table></div></div>';
    return html;
  }

  // Convert zero-based column index to Excel column letter (0 -> A, 25 -> Z, 26 -> AA, up to 16383 -> XFD)
  function getExcelColLetter(index) {
    let letter = '';
    let temp = index;
    while (temp >= 0) {
      letter = String.fromCharCode((temp % 26) + 65) + letter;
      temp = Math.floor(temp / 26) - 1;
    }
    return letter;
  }

  // Realistic Excel Spreadsheet Viewer with auto-adjusting formula bar and grid (Bug 6)
  function excelToHtml(arrayBuffer, filename) {
    if (typeof window.XLSX === 'undefined') {
      return '<p>Excel reader library not loaded. Please refresh the page.</p>';
    }

    try {
      const wb = window.XLSX.read(arrayBuffer, {
        type: 'array',
        cellDates: true,
        cellNF: true,
        cellText: true,
        dateNF: 'yyyy-mm-dd'
      });

      let html = `<p style="margin-bottom:12px;color:var(--text-primary);"><strong style="color:var(--text-primary);"><i class="fas fa-file-excel" style="color:#16a34a;margin-right:6px;"></i>${escHtml(filename)}</strong> — <span style="color:var(--text-muted);">${wb.SheetNames.length} sheet(s)</span></p>`;

      wb.SheetNames.forEach(sheetName => {
        const ws = wb.Sheets[sheetName];
        const data = window.XLSX.utils.sheet_to_json(ws, {
          header: 1,
          raw: false,
          defval: '',
          dateNF: 'yyyy-mm-dd'
        });

        let maxCols = 10;
        if (data && data.length) {
          data.forEach(r => { if (r && r.length > maxCols) maxCols = r.length; });
        }

        const rowCount = Math.max(30, (data ? data.length : 0));
        const maxDisplayRows = Math.min(rowCount, 500);

        html += `<h3 style="margin:16px 0 8px;font-size:15px;color:var(--text-primary);"><i class="fas fa-table-cells" style="color:#16a34a;margin-right:6px;"></i>Sheet: ${escHtml(sheetName)}</h3>`;
        html += `<div class="excel-spreadsheet-container">`;
        html += `
          <div class="excel-formula-bar">
            <span class="excel-fx-badge">fx</span>
            <input type="text" class="excel-formula-input" placeholder="Select cell to view/edit formula or value">
          </div>
          <div class="excel-sheet-viewport">
            <table class="excel-grid-table">
        `;

        html += '<thead><tr><th class="excel-corner" contenteditable="false"></th>';
        for (let c = 0; c < maxCols; c++) {
          html += `<th class="excel-col-hdr" contenteditable="false">${getExcelColLetter(c)}</th>`;
        }
        html += '</tr></thead><tbody>';

        for (let r = 0; r < maxDisplayRows; r++) {
          const rowData = (data && data[r]) ? data[r] : [];
          html += `<tr><th class="excel-row-hdr" contenteditable="false">${r + 1}</th>`;
          for (let c = 0; c < maxCols; c++) {
            const val = (rowData[c] !== undefined && rowData[c] !== null) ? String(rowData[c]) : '';
            html += `<td contenteditable="true">${escHtml(val)}</td>`;
          }
          html += '</tr>';
        }

        if (data && data.length > 500) {
          html += `<tr><th class="excel-row-hdr" contenteditable="false">...</th><td colspan="${maxCols}" style="text-align:center;color:#888;font-style:italic;">... ${data.length - 500} more rows</td></tr>`;
        }
        html += '</tbody></table></div></div>';
      });

      return html;
    } catch (e) {
      return `<p>Error reading Excel file: ${escHtml(e.message)}</p>`;
    }
  }

  // Parse Excel Coordinate String (e.g. A1, Z50, XFD1048576) into { col, row, colLetter }
  function parseExcelCoord(coordStr) {
    if (!coordStr || typeof coordStr !== 'string') return null;
    const match = coordStr.trim().toUpperCase().match(/^([A-Z]+)(\d+)$/);
    if (!match) return null;
    const colLetters = match[1];
    const rowNum = parseInt(match[2], 10);
    if (isNaN(rowNum) || rowNum < 1 || rowNum > 1048576) return null;
    let colIdx = 0;
    for (let i = 0; i < colLetters.length; i++) {
      colIdx = colIdx * 26 + (colLetters.charCodeAt(i) - 64);
    }
    if (colIdx < 1 || colIdx > 16384) return null;
    return { col: colIdx - 1, row: rowNum, colLetter: colLetters };
  }

  // Create Authentic Excel Spreadsheet Grid with 50 Rows × 50 Columns default (Issue 5)
  function createBlankExcelGrid(cols = 50, rows = 50) {
    let html = `<div class="excel-spreadsheet-container" contenteditable="false" data-total-rows="1048576" data-total-cols="16384">`;
    html += `
      <div class="excel-formula-bar" contenteditable="false">
        <input type="text" class="excel-coord-box" value="A1" placeholder="Cell" title="Name Box — Type coordinate (e.g. A1, XFD1048576) and press Enter">
        <span class="excel-fx-badge" contenteditable="false">fx</span>
        <input type="text" class="excel-formula-input" placeholder="Select cell or enter formula / value">
        <button type="button" class="excel-jump-btn" data-jump="home" title="Jump to Home Cell A1" style="font-size:11px;padding:2px 8px;background:var(--bg-tertiary);border:1px solid var(--border);border-radius:4px;color:var(--text-secondary);cursor:pointer;">A1</button>
      </div>
      <div class="excel-sheet-viewport">
        <table class="excel-grid-table">
    `;
    html += '<thead><tr><th class="excel-corner" contenteditable="false"></th>';
    for (let c = 0; c < cols; c++) {
      html += `<th class="excel-col-hdr" contenteditable="false">${getExcelColLetter(c)}</th>`;
    }
    html += '</tr></thead><tbody>';
    for (let r = 0; r < rows; r++) {
      html += `<tr><th class="excel-row-hdr" contenteditable="false">${r + 1}</th>`;
      for (let c = 0; c < cols; c++) {
        const coord = `${getExcelColLetter(c)}${r + 1}`;
        html += `<td contenteditable="true" data-coord="${coord}"></td>`;
      }
      html += '</tr>';
    }
    html += '</tbody></table></div></div>';
    return html;
  }

  // PowerPoint Presentation Viewer & Slide Card Extractor (Bug 12)
  async function pptxToHtml(arrayBuffer, filename) {
    if (typeof window.JSZip === 'undefined') {
      return `<p>JSZip decompression library not loaded. Please refresh the page.</p>`;
    }

    try {
      const zip = await window.JSZip.loadAsync(arrayBuffer);

      // Check for DocFlow lossless presentation snapshot first
      const pptMetaEntry = zip.file('ppt/docflow-meta.json');
      const pptHtmlEntry = zip.file('ppt/docflow-presentation.html');
      if (pptMetaEntry && pptHtmlEntry) {
        try {
          const metaJson = JSON.parse(await pptMetaEntry.async('string'));
          if (metaJson && metaJson.source === 'DocFlow') {
            const savedPresHtml = await pptHtmlEntry.async('string');
            if (savedPresHtml && savedPresHtml.trim()) {
              const docParsed = new DOMParser().parseFromString(savedPresHtml, 'text/html');
              const root = docParsed.getElementById('docflow-pptx-root') || docParsed.body;
              if (root && root.innerHTML.trim()) {
                root.querySelectorAll('.pptx-slide-card').forEach(card => {
                  card.style.height = 'auto';
                  card.style.maxHeight = 'none';
                  card.style.minHeight = card.style.minHeight || '520px';
                  card.style.overflow = 'visible';
                });
                return root.innerHTML;
              }
            }
          }
        } catch (_) {}
      }

      const localOf = (n) => n ? (n.localName || (n.nodeName ? String(n.nodeName).split(':').pop() : '')) : '';
      const attrLocal = (el, name) => {
        if (!el || !el.getAttribute) return null;
        if (el.hasAttribute(name)) return el.getAttribute(name);
        for (const a of (el.attributes || [])) {
          const ln = a.localName || (a.name ? a.name.split(':').pop() : '');
          if (ln === name) return a.value;
        }
        return null;
      };
      const childByLocal = (parent, name) => {
        if (!parent || !parent.childNodes) return null;
        for (let i = 0; i < parent.childNodes.length; i++) {
          const c = parent.childNodes[i];
          if (c.nodeType === 1 && localOf(c) === name) return c;
        }
        return null;
      };
      const childrenByLocal = (parent, name) => {
        const out = [];
        if (!parent || !parent.childNodes) return out;
        for (let i = 0; i < parent.childNodes.length; i++) {
          const c = parent.childNodes[i];
          if (c.nodeType === 1 && localOf(c) === name) out.push(c);
        }
        return out;
      };
      const firstByLocal = (root, name) => {
        if (!root || !root.getElementsByTagName) return null;
        const all = root.getElementsByTagName('*');
        for (let i = 0; i < all.length; i++) {
          if (localOf(all[i]) === name) return all[i];
        }
        return null;
      };
      const allByLocal = (root, name) => {
        const out = [];
        if (!root || !root.getElementsByTagName) return out;
        const all = root.getElementsByTagName('*');
        for (let i = 0; i < all.length; i++) {
          if (localOf(all[i]) === name) out.push(all[i]);
        }
        return out;
      };

      // Preload all ppt/media/* assets into data URLs
      const pptMediaMap = {};
      const pptMediaFiles = [];
      zip.forEach((relPath, entry) => {
        if (/^ppt\/media\//i.test(relPath) && !entry.dir) pptMediaFiles.push({ relPath, entry });
      });
      for (const mf of pptMediaFiles) {
        try {
          const b64 = await mf.entry.async('base64');
          const ext = mf.relPath.split('.').pop().toLowerCase();
          const mime = ext === 'png' ? 'image/png'
            : (ext === 'jpg' || ext === 'jpeg') ? 'image/jpeg'
            : ext === 'gif' ? 'image/gif'
            : ext === 'webp' ? 'image/webp'
            : ext === 'svg' ? 'image/svg+xml'
            : ext === 'bmp' ? 'image/bmp'
            : ext === 'ico' ? 'image/x-icon'
            : 'image/png';
          const dataUrl = `data:${mime};base64,${b64}`;
          pptMediaMap[mf.relPath.toLowerCase()] = dataUrl;
          pptMediaMap[mf.relPath.split('/').pop().toLowerCase()] = dataUrl;
        } catch (_) {}
      }

      const parser = new DOMParser();
      const xmlCache = {};
      const parseZipXml = async (zipPath) => {
        if (!zipPath) return null;
        const norm = zipPath.replace(/^\/+/, '');
        if (xmlCache[norm] !== undefined) return xmlCache[norm];
        const entry = zip.file(norm) || zip.file(norm.toLowerCase());
        if (!entry) { xmlCache[norm] = null; return null; }
        try {
          const doc = parser.parseFromString(await entry.async('string'), 'application/xml');
          xmlCache[norm] = doc;
          return doc;
        } catch (_) {
          xmlCache[norm] = null;
          return null;
        }
      };

      const loadPptRels = async (partPath) => {
        const relsPath = partPath.replace(/^(.*\/)?([^/]+)$/, '$1_rels/$2.rels');
        const relDoc = await parseZipXml(relsPath);
        const map = {};
        if (!relDoc) return map;
        const baseDir = partPath.includes('/') ? partPath.slice(0, partPath.lastIndexOf('/') + 1) : '';
        allByLocal(relDoc, 'Relationship').forEach(rel => {
          const id = rel.getAttribute('Id');
          const target = rel.getAttribute('Target') || '';
          const type = rel.getAttribute('Type') || '';
          if (!id || !target) return;
          let resolved = target;
          if (!/^[a-z]+:/i.test(target)) {
            const parts = (baseDir + target).split('/');
            const normParts = [];
            for (const p of parts) {
              if (!p || p === '.') continue;
              if (p === '..') normParts.pop();
              else normParts.push(p);
            }
            resolved = normParts.join('/');
          }
          map[id] = { target, resolved, type };
        });
        return map;
      };

      const resolveMediaFromRels = (rId, relsMap) => {
        if (!rId) return null;
        const rel = relsMap && relsMap[rId];
        if (!rel) return null;
        if (rel.target && /^data:/i.test(rel.target)) return rel.target;
        const resolvedKey = (rel.resolved || '').toLowerCase();
        const fileKey = (rel.target || '').split('/').pop().toLowerCase();
        const fallbackKey = ('ppt/' + (rel.target || '').replace(/^(\.\.\/)+/, '')).toLowerCase();
        return pptMediaMap[resolvedKey] || pptMediaMap[fallbackKey] || pptMediaMap[fileKey] || null;
      };

      // Parse theme colors & fonts from ppt/theme/theme1.xml
      const theme = {
        colors: {
          dk1: '#000000', lt1: '#ffffff', dk2: '#1e293b', lt2: '#f1f5f9',
          accent1: '#0284c7', accent2: '#ea580c', accent3: '#64748b',
          accent4: '#eab308', accent5: '#3b82f6', accent6: '#16a34a',
          hlink: '#2563eb', folHlink: '#7c3aed'
        },
        majorFont: 'Calibri',
        minorFont: 'Calibri'
      };
      const themeEntryNames = [];
      zip.forEach((p) => { if (/^ppt\/theme\/theme\d+\.xml$/i.test(p)) themeEntryNames.push(p); });
      themeEntryNames.sort();
      if (themeEntryNames.length) {
        const themeDoc = await parseZipXml(themeEntryNames[0]);
        if (themeDoc) {
          const clrScheme = firstByLocal(themeDoc, 'clrScheme');
          if (clrScheme) {
            Array.from(clrScheme.childNodes).forEach(ch => {
              if (ch.nodeType !== 1) return;
              const key = localOf(ch);
              const srgb = firstByLocal(ch, 'srgbClr')?.getAttribute('val');
              const sys = firstByLocal(ch, 'sysClr')?.getAttribute('lastClr') || firstByLocal(ch, 'sysClr')?.getAttribute('val');
              const hex = srgb || sys;
              if (hex && /^[0-9a-fA-F]{6}$/.test(hex)) theme.colors[key] = '#' + hex;
            });
          }
          const majorLatin = firstByLocal(firstByLocal(themeDoc, 'majorFont'), 'latin')?.getAttribute('typeface');
          const minorLatin = firstByLocal(firstByLocal(themeDoc, 'minorFont'), 'latin')?.getAttribute('typeface');
          if (majorLatin && !majorLatin.startsWith('+')) theme.majorFont = majorLatin;
          if (minorLatin && !minorLatin.startsWith('+')) theme.minorFont = minorLatin;
        }
      }

      const PRST_COLORS = {
        black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000', blue: '#0000ff',
        yellow: '#ffff00', cyan: '#00ffff', magenta: '#ff00ff', gray: '#808080', grey: '#808080',
        dkGray: '#404040', ltGray: '#d3d3d3', orange: '#ffa500', purple: '#800080', navy: '#000080',
        teal: '#008080', silver: '#c0c0c0'
      };

      const applyColorTransforms = (hex, clrNode, defaultAlpha = 1) => {
        if (!hex) return null;
        let h = hex.replace(/^#/, '');
        if (h.length === 3) h = h[0] + h[0] + h[1] + h[1] + h[2] + h[2];
        let r = parseInt(h.slice(0, 2), 16);
        let g = parseInt(h.slice(2, 4), 16);
        let b = parseInt(h.slice(4, 6), 16);
        if (isNaN(r) || isNaN(g) || isNaN(b)) return null;
        let alpha = defaultAlpha;

        const lumModEl = childByLocal(clrNode, 'lumMod');
        const lumOffEl = childByLocal(clrNode, 'lumOff');
        const tintEl = childByLocal(clrNode, 'tint');
        const shadeEl = childByLocal(clrNode, 'shade');
        const alphaEl = childByLocal(clrNode, 'alpha');

        if (tintEl) {
          const t = (parseInt(attrLocal(tintEl, 'val') || '100000', 10)) / 100000;
          r = Math.round(r * t + 255 * (1 - t));
          g = Math.round(g * t + 255 * (1 - t));
          b = Math.round(b * t + 255 * (1 - t));
        }
        if (shadeEl) {
          const s = (parseInt(attrLocal(shadeEl, 'val') || '100000', 10)) / 100000;
          r = Math.round(r * s);
          g = Math.round(g * s);
          b = Math.round(b * s);
        }
        if (lumModEl || lumOffEl) {
          const mod = lumModEl ? (parseInt(attrLocal(lumModEl, 'val') || '100000', 10) / 100000) : 1;
          const off = lumOffEl ? (parseInt(attrLocal(lumOffEl, 'val') || '0', 10) / 100000) : 0;
          r = Math.max(0, Math.min(255, Math.round(r * mod + 255 * off)));
          g = Math.max(0, Math.min(255, Math.round(g * mod + 255 * off)));
          b = Math.max(0, Math.min(255, Math.round(b * mod + 255 * off)));
        }
        if (alphaEl) {
          const av = parseInt(attrLocal(alphaEl, 'val') || '100000', 10);
          if (!isNaN(av)) alpha = Math.max(0, Math.min(1, av / 100000));
        }
        const outHex = '#' + [r, g, b].map(x => Math.max(0, Math.min(255, x)).toString(16).padStart(2, '0')).join('');
        const css = alpha < 0.999 ? `rgba(${r},${g},${b},${Number(alpha.toFixed(3))})` : outHex;
        return { hex: outHex, css, alpha };
      };

      const resolvePptColor = (containerEl, phClrHex = null) => {
        if (!containerEl) return null;
        const srgb = childByLocal(containerEl, 'srgbClr') || (localOf(containerEl) === 'srgbClr' ? containerEl : firstByLocal(containerEl, 'srgbClr'));
        if (srgb && attrLocal(srgb, 'val')) {
          return applyColorTransforms('#' + attrLocal(srgb, 'val'), srgb);
        }
        const scheme = childByLocal(containerEl, 'schemeClr') || firstByLocal(containerEl, 'schemeClr');
        if (scheme) {
          let k = attrLocal(scheme, 'val') || '';
          const mapAlias = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
          k = mapAlias[k] || k;
          const base = (k === 'phClr' && phClrHex) ? phClrHex : (theme.colors[k] || null);
          if (base) return applyColorTransforms(base, scheme);
        }
        const prst = childByLocal(containerEl, 'prstClr') || firstByLocal(containerEl, 'prstClr');
        if (prst) {
          const pv = attrLocal(prst, 'val');
          if (pv && PRST_COLORS[pv]) return applyColorTransforms(PRST_COLORS[pv], prst);
        }
        return null;
      };

      const extractPptFill = (holderEl, relsMap) => {
        if (!holderEl) return null;
        if (childByLocal(holderEl, 'noFill')) return { type: 'none' };
        const solid = childByLocal(holderEl, 'solidFill');
        if (solid) {
          const c = resolvePptColor(solid);
          if (c) return { type: 'solid', color: c.css, hex: c.hex };
        }
        const grad = childByLocal(holderEl, 'gradFill');
        if (grad) {
          const stops = allByLocal(grad, 'gs').map(gs => {
            const posRaw = parseInt(attrLocal(gs, 'pos') || '0', 10);
            const posPct = Math.max(0, Math.min(100, Math.round(posRaw / 1000)));
            const col = resolvePptColor(gs);
            return col ? { pos: posPct, color: col.css, hex: col.hex } : null;
          }).filter(Boolean).sort((a, b) => a.pos - b.pos);
          if (stops.length >= 2) {
            const lin = childByLocal(grad, 'lin');
            const angRaw = lin ? parseInt(attrLocal(lin, 'ang') || '5400000', 10) : 5400000;
            const cssDeg = Math.round((angRaw / 60000) + 90) % 360;
            const cssStops = stops.map(s => `${s.color} ${s.pos}%`).join(', ');
            return { type: 'gradient', css: `linear-gradient(${cssDeg}deg, ${cssStops})`, stops, hex: stops[0].hex };
          } else if (stops.length === 1) {
            return { type: 'solid', color: stops[0].color, hex: stops[0].hex };
          }
        }
        const blipFill = childByLocal(holderEl, 'blipFill');
        if (blipFill) {
          const blip = firstByLocal(blipFill, 'blip');
          const rId = blip ? (blip.getAttribute('r:embed') || attrLocal(blip, 'embed') || blip.getAttribute('r:link')) : null;
          const url = resolveMediaFromRels(rId, relsMap);
          if (url) return { type: 'image', url };
        }
        return null;
      };

      const slideFileNames = [];
      zip.forEach((relativePath) => {
        if (/^ppt\/slides\/slide\d+\.xml$/i.test(relativePath)) {
          slideFileNames.push(relativePath);
        }
      });

      if (!slideFileNames.length) {
        return `
          <div class="pptx-container">
            <div class="pptx-slide-card" style="min-height:520px;height:auto;max-height:none;overflow:visible;">
              <div class="pptx-slide-title" contenteditable="true">${escHtml(filename)}</div>
              <div class="pptx-slide-body" contenteditable="true">
                <p>Presentation document loaded.</p>
              </div>
            </div>
          </div>
        `;
      }

      slideFileNames.sort((a, b) => {
        const numA = parseInt((a.match(/\d+/) || [0])[0], 10);
        const numB = parseInt((b.match(/\d+/) || [0])[0], 10);
        return numA - numB;
      });

      let importedRatio = '16:9';
      let slideCxEmu = 12192000;
      let slideCyEmu = 6858000;
      const presDoc = await parseZipXml('ppt/presentation.xml');
      if (presDoc) {
        const sldSz = firstByLocal(presDoc, 'sldSz');
        if (sldSz) {
          const cx = parseInt(sldSz.getAttribute('cx') || '0', 10);
          const cy = parseInt(sldSz.getAttribute('cy') || '0', 10);
          const szType = (sldSz.getAttribute('type') || '').toLowerCase();
          if (cx > 0 && cy > 0) {
            slideCxEmu = cx;
            slideCyEmu = cy;
          }
          if (szType.includes('4x3') || (cx > 0 && cy > 0 && (cx / cy) <= 1.45)) {
            importedRatio = '4:3';
          }
        }
      }

      const stageMaxW = importedRatio === '4:3' ? 720 : 850;
      const baseStageW = stageMaxW - 48;
      const baseStageH = Math.max(400, Math.round(baseStageW * (slideCyEmu / slideCxEmu)));
      const slideCxPt = slideCxEmu / 12700;
      const fontPxScale = baseStageW / Math.max(300, slideCxPt);

      let html = `<div style="margin-bottom:14px;"><strong><i class="fas fa-file-powerpoint" style="color:#ea580c;"></i> ${escHtml(filename)}</strong> — ${slideFileNames.length} slide(s)</div>`;
      html += `<div class="pptx-container" data-slide-ratio="${importedRatio}">`;

      const parseXfrmRaw = (spPrOrGrpPr) => {
        if (!spPrOrGrpPr) return null;
        const xfrm = childByLocal(spPrOrGrpPr, 'xfrm');
        if (!xfrm) return null;
        const off = childByLocal(xfrm, 'off');
        const ext = childByLocal(xfrm, 'ext');
        if (!off || !ext) return null;
        const x = parseInt(off.getAttribute('x') || '0', 10);
        const y = parseInt(off.getAttribute('y') || '0', 10);
        const cx = parseInt(ext.getAttribute('cx') || '0', 10);
        const cy = parseInt(ext.getAttribute('cy') || '0', 10);
        const rot = parseInt(attrLocal(xfrm, 'rot') || '0', 10) / 60000;
        const flipH = attrLocal(xfrm, 'flipH') === '1';
        const flipV = attrLocal(xfrm, 'flipV') === '1';
        const chOff = childByLocal(xfrm, 'chOff');
        const chExt = childByLocal(xfrm, 'chExt');
        return {
          x, y, cx, cy, rot, flipH, flipV,
          chX: chOff ? parseInt(chOff.getAttribute('x') || String(x), 10) : x,
          chY: chOff ? parseInt(chOff.getAttribute('y') || String(y), 10) : y,
          chCx: chExt ? Math.max(1, parseInt(chExt.getAttribute('cx') || String(cx), 10)) : Math.max(1, cx),
          chCy: chExt ? Math.max(1, parseInt(chExt.getAttribute('cy') || String(cy), 10)) : Math.max(1, cy)
        };
      };

      const projectBox = (raw, grpTransform) => {
        if (!raw) return null;
        let x = raw.x, y = raw.y, cx = raw.cx, cy = raw.cy;
        if (grpTransform) {
          const sx = grpTransform.cx / grpTransform.chCx;
          const sy = grpTransform.cy / grpTransform.chCy;
          x = grpTransform.x + (x - grpTransform.chX) * sx;
          y = grpTransform.y + (y - grpTransform.chY) * sy;
          cx = cx * sx;
          cy = cy * sy;
        }
        return {
          x, y, cx, cy,
          rot: raw.rot || 0,
          flipH: !!raw.flipH,
          flipV: !!raw.flipV,
          leftPct: Number(((x / slideCxEmu) * 100).toFixed(2)),
          topPct: Number(((y / slideCyEmu) * 100).toFixed(2)),
          wPct: Number(((Math.max(12700, cx) / slideCxEmu) * 100).toFixed(2)),
          hPct: Number(((Math.max(12700, cy) / slideCyEmu) * 100).toFixed(2))
        };
      };

      const buildPresetShapeSvg = (prst, fillInfo, strokeInfo, uid) => {
        const vbW = 100, vbH = 100;
        let defsHtml = '';
        let fillAttr = 'none';
        if (fillInfo && fillInfo.type === 'solid') {
          fillAttr = fillInfo.color;
        } else if (fillInfo && fillInfo.type === 'gradient' && fillInfo.stops?.length) {
          const gradId = `pptGrad_${uid}`;
          defsHtml = `<defs><linearGradient id="${gradId}" x1="0%" y1="0%" x2="100%" y2="100%">` +
            fillInfo.stops.map(s => `<stop offset="${s.pos}%" stop-color="${escHtml(s.color)}"/>`).join('') +
            `</linearGradient></defs>`;
          fillAttr = `url(#${gradId})`;
        }
        const sw = strokeInfo ? Math.max(1, Math.min(8, strokeInfo.px)) : 0;
        const strokeAttr = strokeInfo ? `stroke="${escHtml(strokeInfo.color)}" stroke-width="${sw}" vector-effect="non-scaling-stroke"${strokeInfo.dashAttr || ''}` : 'stroke="none"';

        let geom = '';
        const p = (prst || 'rect').toLowerCase();
        if (p === 'ellipse' || p === 'oval') {
          geom = `<ellipse cx="50" cy="50" rx="48" ry="48" fill="${fillAttr}" ${strokeAttr}/>`;
        } else if (p.includes('roundrect')) {
          geom = `<rect x="2" y="2" width="96" height="96" rx="14" ry="14" fill="${fillAttr}" ${strokeAttr}/>`;
        } else if (p === 'triangle' || p === 'isoscelestriangle') {
          geom = `<polygon points="50,3 97,97 3,97" fill="${fillAttr}" ${strokeAttr}/>`;
        } else if (p === 'rttriangle') {
          geom = `<polygon points="3,3 97,97 3,97" fill="${fillAttr}" ${strokeAttr}/>`;
        } else if (p === 'diamond') {
          geom = `<polygon points="50,3 97,50 50,97 3,50" fill="${fillAttr}" ${strokeAttr}/>`;
        } else if (p === 'pentagon' || p === 'homeplate') {
          geom = `<polygon points="3,10 75,10 97,50 75,90 3,90" fill="${fillAttr}" ${strokeAttr}/>`;
        } else if (p === 'hexagon') {
          geom = `<polygon points="22,6 78,6 97,50 78,94 22,94 3,50" fill="${fillAttr}" ${strokeAttr}/>`;
        } else if (p === 'rightarrow' || p === 'notchedrightarrow') {
          geom = `<polygon points="3,28 62,28 62,8 97,50 62,92 62,72 3,72" fill="${fillAttr}" ${strokeAttr}/>`;
        } else if (p === 'leftarrow') {
          geom = `<polygon points="97,28 38,28 38,8 3,50 38,92 38,72 97,72" fill="${fillAttr}" ${strokeAttr}/>`;
        } else if (p === 'uparrow') {
          geom = `<polygon points="28,97 28,38 8,38 50,3 92,38 72,38 72,97" fill="${fillAttr}" ${strokeAttr}/>`;
        } else if (p === 'downarrow') {
          geom = `<polygon points="28,3 28,62 8,62 50,97 92,62 72,62 72,3" fill="${fillAttr}" ${strokeAttr}/>`;
        } else if (p === 'chevron') {
          geom = `<polygon points="3,10 72,10 97,50 72,90 3,90 28,50" fill="${fillAttr}" ${strokeAttr}/>`;
        } else if (p.startsWith('star')) {
          const pts = [];
          const count = parseInt(p.replace(/\D/g, ''), 10) || 5;
          for (let k = 0; k < count * 2; k++) {
            const rad = k % 2 === 0 ? 47 : 20;
            const ang = (Math.PI * k) / count - Math.PI / 2;
            pts.push(`${(50 + rad * Math.cos(ang)).toFixed(1)},${(50 + rad * Math.sin(ang)).toFixed(1)}`);
          }
          geom = `<polygon points="${pts.join(' ')}" fill="${fillAttr}" ${strokeAttr}/>`;
        } else if (p === 'plus' || p === 'mathplus') {
          geom = `<polygon points="34,3 66,3 66,34 97,34 97,66 66,66 66,97 34,97 34,66 3,66 3,34 34,34" fill="${fillAttr}" ${strokeAttr}/>`;
        } else if (p === 'heart') {
          geom = `<path d="M50,90 C20,70 5,50 5,30 C5,14 18,5 32,5 C42,5 48,12 50,18 C52,12 58,5 68,5 C82,5 95,14 95,30 C95,50 80,70 50,90 Z" fill="${fillAttr}" ${strokeAttr}/>`;
        } else {
          geom = `<rect x="2" y="2" width="${vbW - 4}" height="${vbH - 4}" rx="2" fill="${fillAttr}" ${strokeAttr}/>`;
        }
        return `<svg class="doc-shape-svg" width="100%" height="100%" viewBox="0 0 ${vbW} ${vbH}" preserveAspectRatio="none" style="display:block;overflow:visible;">${defsHtml}${geom}</svg>`;
      };

      const renderPptParagraphs = (txBody, phDefaults = {}) => {
        if (!txBody) return { parasHtml: [], plainTitle: '' };
        const lstStyle = childByLocal(txBody, 'lstStyle');
        const paras = childrenByLocal(txBody, 'p');
        const paraHtmls = [];
        let plainTitle = '';

        paras.forEach(p => {
          const pPr = childByLocal(p, 'pPr');
          const lvl = pPr ? (attrLocal(pPr, 'lvl') || '0') : '0';
          const lvlTag = `lvl${parseInt(lvl, 10) + 1}pPr`;
          const lvlStylePr = lstStyle ? childByLocal(lstStyle, lvlTag) : null;
          const defRPr = childByLocal(pPr, 'defRPr') || childByLocal(lvlStylePr, 'defRPr');

          const algn = attrLocal(pPr, 'algn') || attrLocal(lvlStylePr, 'algn') || phDefaults.algn || 'l';
          const textAlign = algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : algn === 'just' ? 'justify' : 'left';

          const pStyles = [`text-align:${textAlign}`];
          const lnSpc = childByLocal(pPr, 'lnSpc');
          if (lnSpc) {
            const spcPct = childByLocal(lnSpc, 'spcPct');
            const spcPts = childByLocal(lnSpc, 'spcPts');
            if (spcPct && attrLocal(spcPct, 'val')) {
              const lh = Number((parseInt(attrLocal(spcPct, 'val'), 10) / 100000).toFixed(2));
              if (lh > 0) pStyles.push(`line-height:${lh}`);
            } else if (spcPts && attrLocal(spcPts, 'val')) {
              const lhPt = Number((parseInt(attrLocal(spcPts, 'val'), 10) / 100).toFixed(1));
              if (lhPt > 0) pStyles.push(`line-height:${lhPt}pt`);
            }
          } else {
            pStyles.push('line-height:1.25');
          }

          const spcBef = childByLocal(pPr, 'spcBef');
          const befPts = spcBef ? childByLocal(spcBef, 'spcPts') : null;
          const spcAft = childByLocal(pPr, 'spcAft');
          const aftPts = spcAft ? childByLocal(spcAft, 'spcPts') : null;
          const mtPt = befPts ? Number((parseInt(attrLocal(befPts, 'val') || '0', 10) / 100).toFixed(1)) : 0;
          const mbPt = aftPts ? Number((parseInt(attrLocal(aftPts, 'val') || '0', 10) / 100).toFixed(1)) : 3;
          pStyles.push(`margin:${mtPt}pt 0 ${mbPt}pt 0`);

          const marLAttr = attrLocal(pPr, 'marL') || attrLocal(lvlStylePr, 'marL');
          if (marLAttr) {
            const marPx = Math.round((parseInt(marLAttr, 10) / 12700) * fontPxScale);
            if (marPx > 0) pStyles.push(`padding-left:${marPx}px`);
          } else if (parseInt(lvl, 10) > 0) {
            pStyles.push(`padding-left:${parseInt(lvl, 10) * 18}px`);
          }

          let bulletPrefix = '';
          const buNone = childByLocal(pPr, 'buNone');
          if (!buNone) {
            const buCharEl = childByLocal(pPr, 'buChar') || childByLocal(lvlStylePr, 'buChar');
            const buAutoEl = childByLocal(pPr, 'buAutoNum') || childByLocal(lvlStylePr, 'buAutoNum');
            const buClr = resolvePptColor(childByLocal(pPr, 'buClr') || childByLocal(lvlStylePr, 'buClr'));
            const bColorCss = buClr ? `color:${buClr.css};` : '';
            if (buCharEl) {
              const ch = attrLocal(buCharEl, 'char') || '•';
              bulletPrefix = `<span style="margin-right:6px;${bColorCss}">${escHtml(ch)}</span>`;
            } else if (buAutoEl) {
              bulletPrefix = `<span style="margin-right:6px;${bColorCss}">•</span>`;
            }
          }

          let pContent = '';
          Array.from(p.childNodes).forEach(r => {
            if (r.nodeType !== 1) return;
            const rName = localOf(r);
            if (rName === 'br') {
              pContent += '<br>';
              return;
            }
            if (rName !== 'r' && rName !== 'fld') return;
            const textNode = childByLocal(r, 't') || firstByLocal(r, 't');
            if (!textNode || !textNode.textContent) return;
            const text = textNode.textContent;
            const rPr = childByLocal(r, 'rPr');

            const styles = [];
            const boldVal = attrLocal(rPr, 'b') ?? attrLocal(defRPr, 'b');
            if (boldVal === '1' || boldVal === 'true' || phDefaults.bold) styles.push('font-weight:bold');
            const itVal = attrLocal(rPr, 'i') ?? attrLocal(defRPr, 'i');
            if (itVal === '1' || itVal === 'true') styles.push('font-style:italic');
            const uVal = attrLocal(rPr, 'u') ?? attrLocal(defRPr, 'u');
            const stVal = attrLocal(rPr, 'strike') ?? attrLocal(defRPr, 'strike');
            const hasU = uVal && uVal !== 'none' && uVal !== '0';
            const hasS = stVal && stVal !== 'noStrike' && stVal !== '0';
            if (hasU && hasS) styles.push('text-decoration:underline line-through');
            else if (hasU) styles.push('text-decoration:underline');
            else if (hasS) styles.push('text-decoration:line-through');

            const blVal = parseInt(attrLocal(rPr, 'baseline') || attrLocal(defRPr, 'baseline') || '0', 10);
            if (blVal > 0) styles.push('vertical-align:super;font-size:0.78em');
            else if (blVal < 0) styles.push('vertical-align:sub;font-size:0.78em');

            const szRaw = attrLocal(rPr, 'sz') || attrLocal(defRPr, 'sz');
            const szPt = szRaw ? (parseInt(szRaw, 10) / 100) : (phDefaults.szPt || 16);
            const scaledPx = Math.max(9, Math.round(szPt * fontPxScale));
            styles.push(`font-size:${scaledPx}px`);

            const solidClr = resolvePptColor(childByLocal(rPr, 'solidFill')) || resolvePptColor(childByLocal(defRPr, 'solidFill'));
            if (solidClr) styles.push(`color:${solidClr.css}`);
            else if (phDefaults.color) styles.push(`color:${phDefaults.color}`);

            const hlClr = resolvePptColor(childByLocal(rPr, 'highlight')) || resolvePptColor(childByLocal(defRPr, 'highlight'));
            if (hlClr) styles.push(`background-color:${hlClr.css};padding:0 2px;border-radius:2px`);

            const latin = childByLocal(rPr, 'latin') || childByLocal(rPr, 'ea') || childByLocal(defRPr, 'latin');
            let fontFace = latin ? attrLocal(latin, 'typeface') : '';
            if (fontFace === '+mj-lt') fontFace = theme.majorFont;
            else if (fontFace === '+mn-lt' || !fontFace || fontFace.startsWith('+')) fontFace = phDefaults.font || theme.minorFont;
            if (fontFace) styles.push(`font-family:'${escHtml(fontFace)}', sans-serif`);

            pContent += `<span style="${styles.join(';')}">${escHtml(text)}</span>`;
          });

          if (pContent.trim()) {
            const pText = pContent.replace(/<[^>]+>/g, '').trim();
            if (!plainTitle && pText) plainTitle = pText;
            paraHtmls.push(`<div style="${pStyles.join(';')}">${bulletPrefix}${pContent}</div>`);
          }
        });

        return { parasHtml: paraHtmls, plainTitle };
      };

      for (let i = 0; i < slideFileNames.length; i++) {
        const slidePath = slideFileNames[i];
        const xmlDoc = await parseZipXml(slidePath);
        if (!xmlDoc) continue;
        const slideRels = await loadPptRels(slidePath);

        // Load SlideLayout & SlideMaster for inherited background & placeholders
        let layoutDoc = null, masterDoc = null;
        let layoutRels = {}, masterRels = {};
        const layoutRel = Object.values(slideRels).find(r => /slideLayout/i.test(r.type) || /slideLayout/i.test(r.resolved));
        if (layoutRel?.resolved) {
          layoutDoc = await parseZipXml(layoutRel.resolved);
          layoutRels = await loadPptRels(layoutRel.resolved);
          const masterRel = Object.values(layoutRels).find(r => /slideMaster/i.test(r.type) || /slideMaster/i.test(r.resolved));
          if (masterRel?.resolved) {
            masterDoc = await parseZipXml(masterRel.resolved);
            masterRels = await loadPptRels(masterRel.resolved);
          }
        }

        // Map placeholder frames & default text styles from layout
        const layoutPlaceholders = {};
        if (layoutDoc) {
          allByLocal(layoutDoc, 'sp').forEach(lsp => {
            const lph = firstByLocal(lsp, 'ph');
            if (!lph) return;
            const pType = attrLocal(lph, 'type') || '';
            const pIdx = attrLocal(lph, 'idx') || '';
            const spPrL = childByLocal(lsp, 'spPr');
            const xfrm = parseXfrmRaw(spPrL);
            const lstStyle = firstByLocal(lsp, 'lstStyle');
            const lvl1 = lstStyle ? childByLocal(lstStyle, 'lvl1pPr') : null;
            const defR = lvl1 ? childByLocal(lvl1, 'defRPr') : null;
            const szRaw = defR ? parseInt(attrLocal(defR, 'sz') || '0', 10) : 0;
            const col = resolvePptColor(childByLocal(defR, 'solidFill'));
            const info = {
              xfrm,
              szPt: szRaw > 0 ? szRaw / 100 : (pType.includes('title') || pType === 'ctrTitle' ? 36 : 18),
              bold: pType.includes('title') || pType === 'ctrTitle',
              color: col?.css || '',
              algn: lvl1 ? attrLocal(lvl1, 'algn') : (pType === 'ctrTitle' ? 'ctr' : 'l')
            };
            if (pIdx) layoutPlaceholders[`idx:${pIdx}`] = info;
            if (pType) layoutPlaceholders[`type:${pType}`] = info;
          });
        }

        let slideTransition = 'none';
        const transitionNode = firstByLocal(xmlDoc, 'transition');
        if (transitionNode && transitionNode.firstElementChild) {
          const tName = localOf(transitionNode.firstElementChild).toLowerCase();
          const knownTransitions = ['fade', 'slide', 'push', 'zoom', 'flip', 'slide-up', 'bounce', 'rotate', 'wipe', 'blur', 'cube', 'split', 'flash', 'shutter', 'door', 'fly-in', 'fall'];
          slideTransition = knownTransitions.includes(tName) ? tName : (tName === 'wheel' || tName === 'circle' ? 'rotate' : (tName === 'comb' || tName === 'blinds' ? 'split' : 'fade'));
        }

        // Slide Background inheritance: Slide -> Layout -> Master
        let slideBgCss = '';
        const bgHolders = [
          { doc: xmlDoc, rels: slideRels },
          { doc: layoutDoc, rels: layoutRels },
          { doc: masterDoc, rels: masterRels }
        ];
        for (const bh of bgHolders) {
          if (!bh.doc) continue;
          const bgEl = firstByLocal(bh.doc, 'bg');
          if (!bgEl) continue;
          const bgPr = childByLocal(bgEl, 'bgPr');
          const bgRef = childByLocal(bgEl, 'bgRef');
          if (bgPr) {
            const fill = extractPptFill(bgPr, bh.rels);
            if (fill && fill.type === 'solid') { slideBgCss = `background:${fill.color};`; break; }
            if (fill && fill.type === 'gradient') { slideBgCss = `background:${fill.css};`; break; }
            if (fill && fill.type === 'image') { slideBgCss = `background:url("${fill.url}") center/cover no-repeat #ffffff;`; break; }
          } else if (bgRef) {
            const c = resolvePptColor(bgRef);
            if (c) { slideBgCss = `background:${c.css};`; break; }
          }
        }
        if (!slideBgCss) slideBgCss = 'background:#ffffff;';

        const hasAnimation = !!firstByLocal(xmlDoc, 'timing');
        const spTree = firstByLocal(xmlDoc, 'spTree');
        const stageItems = [];
        const fallbackBlocks = [];
        let slideTitle = '';
        let maxBottomPct = 100;
        let shapeUid = 0;

        const processSpTreeNode = (node, grpTransform = null) => {
          if (!node || node.nodeType !== 1) return;
          const nName = localOf(node);
          if (nName === 'AlternateContent') {
            const choice = childByLocal(node, 'Choice') || childByLocal(node, 'Fallback');
            if (choice) Array.from(choice.childNodes).forEach(ch => processSpTreeNode(ch, grpTransform));
            return;
          }

          if (nName === 'grpSp') {
            const grpSpPr = childByLocal(node, 'grpSpPr');
            const rawGrp = parseXfrmRaw(grpSpPr);
            let nextGrp = rawGrp;
            if (rawGrp && grpTransform) {
              const sx = grpTransform.cx / grpTransform.chCx;
              const sy = grpTransform.cy / grpTransform.chCy;
              nextGrp = {
                x: grpTransform.x + (rawGrp.x - grpTransform.chX) * sx,
                y: grpTransform.y + (rawGrp.y - grpTransform.chY) * sy,
                cx: rawGrp.cx * sx,
                cy: rawGrp.cy * sy,
                chX: rawGrp.chX,
                chY: rawGrp.chY,
                chCx: rawGrp.chCx,
                chCy: rawGrp.chCy
              };
            }
            Array.from(node.childNodes).forEach(ch => processSpTreeNode(ch, nextGrp || grpTransform));
            return;
          }

          if (nName === 'pic') {
            const blipFill = childByLocal(node, 'blipFill');
            const blip = blipFill ? firstByLocal(blipFill, 'blip') : firstByLocal(node, 'blip');
            const svgBlip = blip ? firstByLocal(blip, 'svgBlip') : null;
            const svgRid = svgBlip ? (svgBlip.getAttribute('r:embed') || attrLocal(svgBlip, 'embed')) : null;
            const rasterRid = blip ? (blip.getAttribute('r:embed') || attrLocal(blip, 'embed') || blip.getAttribute('r:link')) : null;
            const imgUrl = (svgRid && resolveMediaFromRels(svgRid, slideRels)) || resolveMediaFromRels(rasterRid, slideRels);
            if (!imgUrl) return;

            const spPr = childByLocal(node, 'spPr');
            const rawBox = parseXfrmRaw(spPr);
            const box = projectBox(rawBox, grpTransform);
            const prst = attrLocal(childByLocal(spPr, 'prstGeom'), 'prst') || 'rect';
            const radiusCss = prst === 'ellipse' ? 'border-radius:50%;' : (prst.toLowerCase().includes('roundrect') ? 'border-radius:10px;' : 'border-radius:4px;');

            if (box) {
              maxBottomPct = Math.max(maxBottomPct, box.topPct + box.hPct);
              const tForms = [];
              if (box.rot) tForms.push(`rotate(${box.rot}deg)`);
              if (box.flipH) tForms.push('scaleX(-1)');
              if (box.flipV) tForms.push('scaleY(-1)');
              const tCss = tForms.length ? `transform:${tForms.join(' ')};` : '';
              stageItems.push(
                `<div style="position:absolute;left:${box.leftPct}%;top:${box.topPct}%;width:${box.wPct}%;height:${box.hPct}%;${tCss}z-index:2;overflow:hidden;${radiusCss}">` +
                `<img src="${imgUrl}" alt="Slide image" style="width:100%;height:100%;object-fit:contain;margin:0;display:block;${radiusCss}" draggable="true">` +
                `</div>`
              );
            } else {
              fallbackBlocks.push(`<img src="${imgUrl}" alt="Slide image" style="max-width:92%;height:auto;${radiusCss}margin:8px 0;" draggable="true">`);
            }
            return;
          }

          if (nName === 'cxnSp') {
            const spPr = childByLocal(node, 'spPr');
            const box = projectBox(parseXfrmRaw(spPr), grpTransform);
            if (!box) return;
            maxBottomPct = Math.max(maxBottomPct, box.topPct + Math.max(1.5, box.hPct));
            const ln = childByLocal(spPr, 'ln');
            const lnClr = resolvePptColor(childByLocal(ln, 'solidFill')) || { css: '#475569' };
            const wPt = ln && attrLocal(ln, 'w') ? Math.max(1, Math.min(10, Number((parseInt(attrLocal(ln, 'w'), 10) / 12700).toFixed(2)))) : 1.5;
            const dashVal = attrLocal(childByLocal(ln, 'prstDash'), 'val') || '';
            const dashAttr = dashVal.includes('dot') ? ' stroke-dasharray="3,4"' : (dashVal.includes('dash') ? ' stroke-dasharray="8,5"' : '');
            const x1 = box.flipH ? 100 : 0;
            const x2 = box.flipH ? 0 : 100;
            const y1 = box.flipV ? 100 : 0;
            const y2 = box.flipV ? 0 : 100;
            const uid = `${i}_${++shapeUid}`;
            const tailType = attrLocal(childByLocal(ln, 'tailEnd'), 'type');
            const hasArrow = tailType && tailType !== 'none';
            const markerDef = hasArrow ? `<defs><marker id="pptArr_${uid}" markerWidth="8" markerHeight="8" refX="6" refY="3" orient="auto"><path d="M0,0 L6,3 L0,6 Z" fill="${escHtml(lnClr.css)}"/></marker></defs>` : '';
            const markerAttr = hasArrow ? ` marker-end="url(#pptArr_${uid})"` : '';
            stageItems.push(
              `<div class="doc-custom-line" style="position:absolute;left:${box.leftPct}%;top:${box.topPct}%;width:${Math.max(1.5, box.wPct)}%;height:${Math.max(1.5, box.hPct)}%;pointer-events:none;z-index:2;">` +
              `<svg width="100%" height="100%" viewBox="0 0 100 100" preserveAspectRatio="none" style="display:block;overflow:visible;">${markerDef}` +
              `<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${escHtml(lnClr.css)}" stroke-width="${wPt}" vector-effect="non-scaling-stroke"${dashAttr}${markerAttr}/>` +
              `</svg></div>`
            );
            return;
          }

          if (nName === 'graphicFrame') {
            const xfrmEl = childByLocal(node, 'xfrm');
            let rawBox = null;
            if (xfrmEl) {
              const off = childByLocal(xfrmEl, 'off');
              const ext = childByLocal(xfrmEl, 'ext');
              if (off && ext) {
                rawBox = {
                  x: parseInt(off.getAttribute('x') || '0', 10),
                  y: parseInt(off.getAttribute('y') || '0', 10),
                  cx: parseInt(ext.getAttribute('cx') || '0', 10),
                  cy: parseInt(ext.getAttribute('cy') || '0', 10)
                };
              }
            }
            const box = projectBox(rawBox, grpTransform);
            const tbl = firstByLocal(node, 'tbl');
            if (tbl) {
              const gridCols = allByLocal(childByLocal(tbl, 'tblGrid'), 'gridCol').map(gc => parseInt(gc.getAttribute('w') || '1', 10));
              const totalColW = gridCols.reduce((a, b) => a + b, 0) || 1;
              let tHtml = '<table class="doc-table" style="border-collapse:collapse;width:100%;table-layout:fixed;margin:0;background:#ffffff;">';
              if (gridCols.length) {
                tHtml += '<colgroup>' + gridCols.map(w => `<col style="width:${Number(((w / totalColW) * 100).toFixed(2))}%;">`).join('') + '</colgroup>';
              }
              tHtml += '<tbody>';
              childrenByLocal(tbl, 'tr').forEach(tr => {
                tHtml += '<tr>';
                childrenByLocal(tr, 'tc').forEach(tc => {
                  const tcPr = childByLocal(tc, 'tcPr');
                  const rowSpan = tc.getAttribute('rowSpan');
                  const gridSpan = tc.getAttribute('gridSpan');
                  if (tc.getAttribute('hMerge') === '1' || tc.getAttribute('vMerge') === '1') return;
                  let cCss = 'border:1px solid #cbd5e1;padding:4px 7px;vertical-align:middle;word-break:break-word;overflow-wrap:anywhere;';
                  const fill = tcPr ? extractPptFill(tcPr, slideRels) : null;
                  if (fill && fill.type === 'solid') cCss += `background-color:${fill.color};`;
                  const txBody = childByLocal(tc, 'txBody');
                  const cellParas = renderPptParagraphs(txBody, { szPt: 13 }).parasHtml.join('');
                  const spanAttrs = `${gridSpan && parseInt(gridSpan, 10) > 1 ? ` colspan="${parseInt(gridSpan, 10)}"` : ''}${rowSpan && parseInt(rowSpan, 10) > 1 ? ` rowspan="${parseInt(rowSpan, 10)}"` : ''}`;
                  tHtml += `<td${spanAttrs} style="${cCss}">${cellParas || '<br>'}</td>`;
                });
                tHtml += '</tr>';
              });
              tHtml += '</tbody></table>';
              if (box) {
                maxBottomPct = Math.max(maxBottomPct, box.topPct + box.hPct);
                stageItems.push(`<div style="position:absolute;left:${box.leftPct}%;top:${box.topPct}%;width:${box.wPct}%;min-height:${box.hPct}%;z-index:3;">${tHtml}</div>`);
              } else {
                fallbackBlocks.push(tHtml);
              }
            }
            return;
          }

          if (nName === 'sp') {
            const nvSpPr = childByLocal(node, 'nvSpPr');
            const nvPr = childByLocal(nvSpPr, 'nvPr');
            const ph = nvPr ? childByLocal(nvPr, 'ph') : null;
            const phType = ph ? (attrLocal(ph, 'type') || '') : '';
            const phIdx = ph ? (attrLocal(ph, 'idx') || '') : '';
            const isTitle = phType === 'title' || phType === 'ctrTitle';
            const phDefaults = (phIdx && layoutPlaceholders[`idx:${phIdx}`]) || (phType && layoutPlaceholders[`type:${phType}`]) || {};

            const spPr = childByLocal(node, 'spPr');
            let rawBox = parseXfrmRaw(spPr);
            if (!rawBox && phDefaults.xfrm) rawBox = phDefaults.xfrm;
            const box = projectBox(rawBox, grpTransform);

            const prst = attrLocal(childByLocal(spPr, 'prstGeom'), 'prst') || 'rect';
            const fillInfo = extractPptFill(spPr, slideRels);
            const ln = childByLocal(spPr, 'ln');
            let strokeInfo = null;
            if (ln && !childByLocal(ln, 'noFill')) {
              const lnClr = resolvePptColor(childByLocal(ln, 'solidFill'));
              if (lnClr) {
                const lw = attrLocal(ln, 'w') ? Math.max(0.75, Math.min(8, Number((parseInt(attrLocal(ln, 'w'), 10) / 12700).toFixed(2)))) : 1.25;
                const dVal = attrLocal(childByLocal(ln, 'prstDash'), 'val') || '';
                const dAttr = dVal.includes('dot') ? ' stroke-dasharray="3,4"' : (dVal.includes('dash') ? ' stroke-dasharray="8,5"' : '');
                strokeInfo = { color: lnClr.css, px: lw, dashAttr: dAttr };
              }
            }

            const txBody = childByLocal(node, 'txBody');
            const bodyPr = txBody ? childByLocal(txBody, 'bodyPr') : null;
            const anchorAttr = attrLocal(bodyPr, 'anchor') || (isTitle && phType === 'ctrTitle' ? 'ctr' : 't');
            const justifyContent = anchorAttr === 'ctr' ? 'center' : anchorAttr === 'b' ? 'flex-end' : 'flex-start';

            const renderedTx = renderPptParagraphs(txBody, {
              szPt: phDefaults.szPt || (isTitle ? 32 : 16),
              bold: isTitle || phDefaults.bold,
              color: phDefaults.color || '',
              algn: phDefaults.algn || 'l'
            });
            if (isTitle && renderedTx.plainTitle && !slideTitle) {
              slideTitle = renderedTx.plainTitle;
            } else if (!slideTitle && renderedTx.plainTitle && renderedTx.plainTitle.length <= 90) {
              slideTitle = renderedTx.plainTitle;
            }

            const hasVisualShape = (fillInfo && fillInfo.type !== 'none') || !!strokeInfo || (prst !== 'rect' && prst !== 'textBox');
            const textHtml = renderedTx.parasHtml.join('');

            if (box) {
              const rotCss = box.rot ? `transform:rotate(${box.rot}deg);` : '';
              if (hasVisualShape) {
                maxBottomPct = Math.max(maxBottomPct, box.topPct + box.hPct);
                const uid = `${i}_${++shapeUid}`;
                const svgHtml = buildPresetShapeSvg(prst, fillInfo, strokeInfo, uid);
                stageItems.push(
                  `<div class="doc-shape-container pptx-imported-shape" data-wrap="slide-free" data-shape="${escHtml(prst)}" contenteditable="false" style="position:absolute;left:${box.leftPct}%;top:${box.topPct}%;width:${box.wPct}%;height:${box.hPct}%;${rotCss}z-index:2;box-sizing:border-box;">` +
                  `${svgHtml}` +
                  `${textHtml ? `<div class="doc-shape-text-editor" contenteditable="true" style="display:flex;flex-direction:column;justify-content:${justifyContent};align-items:stretch;text-align:inherit;padding:6px 10px;">${textHtml}</div>` : ''}` +
                  `</div>`
                );
              } else if (textHtml) {
                maxBottomPct = Math.max(maxBottomPct, box.topPct + box.hPct);
                const extraPad = isTitle ? 'font-weight:700;' : '';
                stageItems.push(
                  `<div class="pptx-slide-text-layer${isTitle ? ' pptx-slide-title' : ''}" contenteditable="true" style="position:absolute;left:${box.leftPct}%;top:${box.topPct}%;width:${box.wPct}%;min-height:${box.hPct}%;height:auto;overflow:visible;display:flex;flex-direction:column;justify-content:${justifyContent};padding:2px 4px;${extraPad}${rotCss}z-index:4;">` +
                  `${textHtml}` +
                  `</div>`
                );
              }
            } else if (textHtml) {
              fallbackBlocks.push(textHtml);
            }
          }
        };

        if (spTree) {
          Array.from(spTree.childNodes).forEach(ch => processSpTreeNode(ch, null));
        }

        if (!slideTitle) {
          slideTitle = `Slide ${i + 1}`;
        }

        const stageHpx = Math.max(baseStageH, Math.round(baseStageH * (maxBottomPct / 100)));
        let bodyHtml = '';
        if (stageItems.length > 0) {
          bodyHtml = `<div class="pptx-slide-stage" style="position:relative;width:100%;min-height:${stageHpx}px;overflow:visible;">${stageItems.join('')}${fallbackBlocks.join('')}</div>`;
        } else if (fallbackBlocks.length > 0) {
          bodyHtml = fallbackBlocks.join('');
        } else {
          bodyHtml = '<p style="color:#94a3b8;font-style:italic;">Empty slide content</p>';
        }

        const animAttr = hasAnimation ? ' data-animation="fade-in"' : '';
        const cardMinH = Math.max(520, stageHpx + 48);

        html += `
          <div class="pptx-slide-wrapper" data-transition="${slideTransition}" data-slide-ratio="${importedRatio}" style="position:relative;margin:28px auto;max-width:${stageMaxW}px;">
            <div class="slide-quick-action-bar" contenteditable="false">
              <button class="slide-plus-action-btn" title="Add elements to slide (+)" aria-label="Add elements to slide">
                <i class="fas fa-plus"></i>
              </button>
              <div class="slide-plus-menu" role="menu">
                <div class="slide-plus-menu-title">Insert Into Slide</div>
                <button class="slide-plus-menu-item" data-action="rect"><i class="fas fa-vector-square" style="color:#0284c7;"></i> Rectangle Box</button>
                <button class="slide-plus-menu-item" data-action="nested-rect"><i class="fas fa-layer-group" style="color:#8b5cf6;"></i> Nested Card</button>
                <button class="slide-plus-menu-item" data-action="bullets"><i class="fas fa-list-ul" style="color:#10b981;"></i> Bullet Points</button>
                <div class="slide-plus-menu-sep"></div>
                <div class="slide-plus-menu-title">Shapes</div>
                <div class="slide-plus-shapes-grid">
                  <button class="slide-shape-quick-btn" data-shape="circle" title="Circle"><i class="fas fa-circle"></i></button>
                  <button class="slide-shape-quick-btn" data-shape="star" title="Star"><i class="fas fa-star"></i></button>
                  <button class="slide-shape-quick-btn" data-shape="arrow-right" title="Arrow"><i class="fas fa-arrow-right"></i></button>
                  <button class="slide-shape-quick-btn" data-shape="diamond" title="Diamond"><i class="fas fa-diamond"></i></button>
                </div>
                <div class="slide-plus-menu-sep"></div>
                <div class="slide-plus-menu-title">Slide Layout Formats</div>
                <button class="slide-plus-menu-item" data-action="layout-blank"><i class="fas fa-square" style="color:#94a3b8;"></i> Blank Canvas</button>
                <button class="slide-plus-menu-item" data-action="layout-split"><i class="fas fa-columns" style="color:#f59e0b;"></i> Split 2 Columns</button>
                <button class="slide-plus-menu-item" data-action="layout-cards"><i class="fas fa-table-cells-large" style="color:#06b6d4;"></i> 3 Card Blocks</button>
                <div class="slide-plus-menu-sep"></div>
                <button class="slide-plus-menu-item slide-plus-next-btn" data-action="add-next-slide"><i class="fas fa-circle-plus" style="color:#ea580c;"></i> Add Next Slide</button>
              </div>
            </div>
            <div class="pptx-slide-card"${animAttr} data-slide="${i + 1}" contenteditable="true" style="aspect-ratio:${importedRatio === '4:3' ? '4/3' : '16/9'};width:100%;max-width:${stageMaxW}px;min-height:${cardMinH}px;height:auto;max-height:none;overflow:visible;${slideBgCss}border:1px solid var(--border);border-radius:12px;padding:24px;box-shadow:var(--shadow-md);outline:none;position:relative;box-sizing:border-box;word-break:break-word;overflow-wrap:break-word;display:flex;flex-direction:column;">
              <div class="pptx-slide-title" data-slide-title-meta="${escHtml(slideTitle)}" style="display:none;">${escHtml(slideTitle)}</div>
              <div class="pptx-slide-body" contenteditable="true" style="flex:1 0 auto;overflow:visible;">
                ${bodyHtml}
              </div>
            </div>
          </div>
        `;
      }

      html += '</div>';
      return html;
    } catch (err) {
      console.error('PPTX parse error:', err);
      return `
        <div class="pptx-container">
          <div class="pptx-slide-card" style="min-height:520px;height:auto;max-height:none;overflow:visible;">
            <div class="pptx-slide-title" contenteditable="true">${escHtml(filename)}</div>
            <div class="pptx-slide-body" contenteditable="true">
              <p>Presentation document loaded. ${(err && err.message) ? escHtml(err.message) : ''}</p>
            </div>
          </div>
        </div>
      `;
    }
  }

  function createBlankPresentation() {
    function slideTpl(idx) {
      return `
        <div class="pptx-slide-wrapper" style="position:relative;margin:28px auto;max-width:850px;">
          <div class="slide-quick-action-bar" contenteditable="false">
            <button class="slide-plus-action-btn" title="Add elements to slide (+)" aria-label="Add elements to slide">
              <i class="fas fa-plus"></i>
            </button>
            <div class="slide-plus-menu" role="menu">
              <div class="slide-plus-menu-title">Insert Into Slide</div>
              <button class="slide-plus-menu-item" data-action="textbox"><i class="fas fa-font" style="color:#0284c7;"></i> Text Box</button>
              <button class="slide-plus-menu-item" data-action="rect"><i class="fas fa-vector-square" style="color:#0284c7;"></i> Rectangle Box</button>
              <button class="slide-plus-menu-item" data-action="nested-rect"><i class="fas fa-layer-group" style="color:#8b5cf6;"></i> Nested Card</button>
              <button class="slide-plus-menu-item" data-action="bullets"><i class="fas fa-list-ul" style="color:#10b981;"></i> Bullet Points</button>
              <div class="slide-plus-menu-sep"></div>
              <div class="slide-plus-menu-title">Shapes</div>
              <div class="slide-plus-shapes-grid">
                <button class="slide-shape-quick-btn" data-shape="circle" title="Circle"><i class="fas fa-circle"></i></button>
                <button class="slide-shape-quick-btn" data-shape="star" title="Star"><i class="fas fa-star"></i></button>
                <button class="slide-shape-quick-btn" data-shape="arrow-right" title="Arrow"><i class="fas fa-arrow-right"></i></button>
                <button class="slide-shape-quick-btn" data-shape="diamond" title="Diamond"><i class="fas fa-diamond"></i></button>
              </div>
              <div class="slide-plus-menu-sep"></div>
              <div class="slide-plus-menu-title">Slide Layout Formats</div>
              <button class="slide-plus-menu-item" data-action="layout-blank"><i class="fas fa-square" style="color:#94a3b8;"></i> Blank Canvas</button>
              <button class="slide-plus-menu-item" data-action="layout-split"><i class="fas fa-columns" style="color:#f59e0b;"></i> Split 2 Columns</button>
              <button class="slide-plus-menu-item" data-action="layout-cards"><i class="fas fa-table-cells-large" style="color:#06b6d4;"></i> 3 Card Blocks</button>
              <div class="slide-plus-menu-sep"></div>
              <button class="slide-plus-menu-item slide-plus-next-btn" data-action="add-next-slide"><i class="fas fa-circle-plus" style="color:#ea580c;"></i> Add Next Slide</button>
            </div>
          </div>
          <div class="pptx-slide-card" contenteditable="true" data-slide="${idx}" style="aspect-ratio:16/9;width:100%;max-width:850px;min-height:520px;height:auto;max-height:none;overflow:visible;background:var(--bg-secondary);border:1px solid var(--border);border-radius:12px;padding:36px;box-shadow:var(--shadow-md);outline:none;position:relative;box-sizing:border-box;">
            <p class="slide-placeholder-text" style="color:var(--text-muted);font-style:italic;margin:0;">Empty slide. Click here or use the "+" button at top-right to add rectangle, shapes, or bullet points...</p>
          </div>
        </div>`;
    }
    return slideTpl(1);
  }

  function scopeImportedHtmlCss(cssText, scopeSelector = '.docflow-imported-html') {
    if (!cssText) return '';
    const preservedAt = [];
    let masked = String(cssText).replace(/@(?:keyframes|font-face)[^{]*\{(?:[^{}]*|\{[^{}]*\})*\}/gi, (m) => {
      preservedAt.push(m);
      return `\u0000AT${preservedAt.length - 1}\u0000`;
    });
    masked = masked.replace(/([^{}@;\u0000]+)\{/g, (match, selectors) => {
      const scoped = selectors.split(',').map(sel => {
        const s = sel.trim();
        if (!s) return s;
        if (/^(?:html|body|:root)(\b|$)/i.test(s)) {
          return s.replace(/^(?:html|body|:root)\b/i, scopeSelector);
        }
        return `${scopeSelector} ${s}`;
      }).join(', ');
      return `${scoped} {`;
    });
    return masked.replace(/\u0000AT(\d+)\u0000/g, (_, idx) => preservedAt[+idx] || '');
  }

  function importHtmlDocumentToEditorHtml(rawHtml) {
    if (!rawHtml || !rawHtml.trim()) return '<p><br></p>';
    try {
      const parser = new DOMParser();
      const doc = parser.parseFromString(rawHtml, 'text/html');
      doc.querySelectorAll('script, noscript, link[rel="stylesheet"]').forEach(el => el.remove());

      let styleCss = '';
      doc.querySelectorAll('style').forEach(st => {
        const txt = (st.textContent || '').trim();
        if (txt && !txt.includes('DOCFLOW_PORTABLE_STYLES') && !txt.includes('#docflow-html-root')) {
          styleCss += scopeImportedHtmlCss(txt, '#editor .docflow-imported-html') + '\n';
        }
        st.remove();
      });

      const docflowRoot = doc.getElementById('docflow-html-root') || doc.getElementById('docflow-content-root');
      const bodyEl = doc.body;
      const bodyStyleParts = [];
      const rawBodyStyle = bodyEl?.getAttribute('style') || '';
      if (rawBodyStyle) {
        rawBodyStyle.split(';').forEach(decl => {
          const idx = decl.indexOf(':');
          if (idx === -1) return;
          const prop = decl.slice(0, idx).trim().toLowerCase();
          const val = decl.slice(idx + 1).trim();
          if (!val) return;
          if (['color', 'background', 'background-color', 'font-family', 'font-size', 'line-height', 'text-align'].includes(prop)) {
            bodyStyleParts.push(`${prop}:${val}`);
          }
        });
      }
      if (docflowRoot) {
        const rStyle = docflowRoot.getAttribute('style');
        if (rStyle) bodyStyleParts.push(rStyle);
      }

      const sourceContainer = docflowRoot || bodyEl;
      if (!sourceContainer) return escHtml(rawHtml);

      sourceContainer.querySelectorAll('i, svg, .doc-shape-container').forEach(el => {
        const cls = typeof el.className === 'string' ? el.className : '';
        if (el.tagName === 'I' && /\bfa[srlbd]?\b|\bbi-|\bicon/i.test(cls)) {
          el.setAttribute('contenteditable', 'false');
        }
      });

      const styleTag = styleCss.trim() ? `<style data-df-imported-style="true">${styleCss}</style>` : '';
      const colsClass = docflowRoot?.className ? ` ${escHtml(docflowRoot.className)}` : '';
      const styleAttr = bodyStyleParts.length ? ` style="${escHtml(bodyStyleParts.join(';'))}"` : '';
      const inner = sourceContainer.innerHTML || '';
      if (!inner.trim()) return '<p><br></p>';
      return `${styleTag}<div class="docflow-imported-html${colsClass}"${styleAttr}>${inner}</div>`;
    } catch (_) {
      return escHtml(rawHtml);
    }
  }

  function basicMarkdownToHtml(md) {
    if (!md) return '<p><br></p>';
    md = String(md).replace(/\r\n/g, '\n').replace(/\r/g, '\n');

    const codeBlocks = [];
    md = md.replace(/```([a-zA-Z0-9_-]*)\n([\s\S]*?)```/g, (m, lang, code) => {
      codeBlocks.push({ lang: (lang || '').trim(), code });
      return '\u0000CB' + (codeBlocks.length - 1) + '\u0000';
    });

    const rawHtmlBlocks = [];
    md = md.replace(/(<(?:svg|table|div|section|article|blockquote|style|figure|pre)\b[^>]*>[\s\S]*?<\/(?:svg|table|div|section|article|blockquote|style|figure|pre)>|<!--[\s\S]*?-->|<(?:img|hr|br)\b[^>]*\/?>)/gi, (m) => {
      rawHtmlBlocks.push(m);
      return '\u0000HB' + (rawHtmlBlocks.length - 1) + '\u0000';
    });

    const formatInlineMd = (text) => {
      const htmlTokens = [];
      let s = String(text || '').replace(/<\/?[a-zA-Z][^>]*>/g, (tag) => {
        htmlTokens.push(tag);
        return '\u0000IT' + (htmlTokens.length - 1) + '\u0000';
      });
      const inlineCodes = [];
      s = s.replace(/`([^`\n]+)`/g, (_, c) => {
        inlineCodes.push(`<code>${escHtml(c)}</code>`);
        return '\u0000IC' + (inlineCodes.length - 1) + '\u0000';
      });
      s = s.replace(/!\[([^\]]*)\]\(([^)\s]+)(?:\s+"([^"]*)")?\)/g, (_, alt, src, title) => {
        const tAttr = title ? ` title="${escHtml(title)}"` : '';
        return `<img src="${escHtml(src)}" alt="${escHtml(alt)}"${tAttr} style="max-width:100%;height:auto;margin:6px 0;">`;
      });
      s = s.replace(/\[([^\]]+)\]\(([^)\s]+)\)/g, '<a href="$2" target="_blank" rel="noopener">$1</a>');
      s = s.replace(/==(.+?)==/g, '<mark style="background:#fef08a;padding:0 2px;border-radius:2px;">$1</mark>');
      s = s.replace(/~~(.+?)~~/g, '<del>$1</del>');
      s = s.replace(/\*\*\*(.+?)\*\*\*/g, '<strong><em>$1</em></strong>');
      s = s.replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>');
      s = s.replace(/(^|[^\w*])\*([^*\n]+?)\*([^\w*]|$)/g, '$1<em>$2</em>$3');
      s = s.replace(/\u0000IC(\d+)\u0000/g, (_, idx) => inlineCodes[+idx] || '');
      s = s.replace(/\u0000IT(\d+)\u0000/g, (_, idx) => htmlTokens[+idx] || '');
      return s;
    };

    const lines = md.split('\n');
    const out = [];
    let i = 0;

    while (i < lines.length) {
      const line = lines[i];
      const trimmed = line.trim();

      if (!trimmed) {
        i++;
        continue;
      }
      if (/^\u0000CB\d+\u0000$/.test(trimmed) || /^\u0000HB\d+\u0000$/.test(trimmed)) {
        out.push(trimmed);
        i++;
        continue;
      }

      const hMatch = trimmed.match(/^(#{1,6})\s+(.+)$/);
      if (hMatch) {
        const lvl = hMatch[1].length;
        out.push(`<h${lvl}>${formatInlineMd(hMatch[2])}</h${lvl}>`);
        i++;
        continue;
      }

      if (/^(?:-{3,}|\*{3,}|_{3,})$/.test(trimmed)) {
        out.push('<hr>');
        i++;
        continue;
      }

      if (line.includes('|') && i + 1 < lines.length && /^\s*\|?\s*:?-{2,}:?\s*(?:\|\s*:?-{2,}:?\s*)+\|?\s*$/.test(lines[i + 1])) {
        const parseCells = (rowStr) => rowStr.trim().replace(/^\|/, '').replace(/\|$/, '').split(/(?<!\\)\|/).map(c => c.replace(/\\\|/g, '|').trim());
        const headers = parseCells(line);
        const aligns = parseCells(lines[i + 1]).map(sep => {
          if (sep.startsWith(':') && sep.endsWith(':')) return 'center';
          if (sep.endsWith(':')) return 'right';
          return 'left';
        });
        let tbl = '<table class="doc-table" style="border-collapse:collapse;width:100%;margin:10px 0;"><thead><tr>';
        headers.forEach((h, cIdx) => {
          const al = aligns[cIdx] || 'left';
          tbl += `<th style="border:1px solid #cbd5e1;padding:6px 10px;text-align:${al};">${formatInlineMd(h)}</th>`;
        });
        tbl += '</tr></thead><tbody>';
        i += 2;
        while (i < lines.length && lines[i].includes('|') && lines[i].trim() !== '') {
          const rowCells = parseCells(lines[i]);
          tbl += '<tr>';
          headers.forEach((_, cIdx) => {
            const al = aligns[cIdx] || 'left';
            tbl += `<td style="border:1px solid #cbd5e1;padding:6px 10px;text-align:${al};">${formatInlineMd(rowCells[cIdx] || '')}</td>`;
          });
          tbl += '</tr>';
          i++;
        }
        tbl += '</tbody></table>';
        out.push(tbl);
        continue;
      }

      if (/^>\s?/.test(trimmed)) {
        const bqLines = [];
        while (i < lines.length && /^>\s?/.test(lines[i].trim())) {
          bqLines.push(formatInlineMd(lines[i].trim().replace(/^>\s?/, '')));
          i++;
        }
        out.push(`<blockquote>${bqLines.join('<br>')}</blockquote>`);
        continue;
      }

      const ulMatch = line.match(/^\s*[-*+]\s+(.*)$/);
      const olMatch = line.match(/^\s*\d+\.\s+(.*)$/);
      if (ulMatch || olMatch) {
        const isOl = !!olMatch;
        const listTag = isOl ? 'ol' : 'ul';
        let listHtml = `<${listTag} style="margin:6px 0 8px 24px;">`;
        while (i < lines.length) {
          const m = isOl ? lines[i].match(/^\s*\d+\.\s+(.*)$/) : lines[i].match(/^\s*[-*+]\s+(.*)$/);
          if (!m) break;
          let itemTxt = m[1];
          const taskMatch = itemTxt.match(/^\[(x|X| )\]\s+(.*)$/);
          if (taskMatch) {
            const checked = taskMatch[1].toLowerCase() === 'x';
            itemTxt = `<input type="checkbox"${checked ? ' checked' : ''} disabled style="margin-right:6px;">${formatInlineMd(taskMatch[2])}`;
          } else {
            itemTxt = formatInlineMd(itemTxt);
          }
          listHtml += `<li>${itemTxt}</li>`;
          i++;
        }
        listHtml += `</${listTag}>`;
        out.push(listHtml);
        continue;
      }

      const paraLines = [];
      while (i < lines.length) {
        const cur = lines[i];
        const ct = cur.trim();
        if (!ct || /^(#{1,6})\s+/.test(ct) || /^(?:-{3,}|\*{3,}|_{3,})$/.test(ct) || /^>\s?/.test(ct) || /^\s*(?:[-*+]|\d+\.)\s+/.test(cur) || /^\u0000(?:CB|HB)\d+\u0000$/.test(ct)) {
          break;
        }
        if (cur.includes('|') && i + 1 < lines.length && /^\s*\|?\s*:?-{2,}:?\s*(?:\|\s*:?-{2,}:?\s*)+\|?\s*$/.test(lines[i + 1])) {
          break;
        }
        paraLines.push(formatInlineMd(cur));
        i++;
      }
      if (paraLines.length) {
        out.push(`<p style="margin:0 0 8px 0;">${paraLines.join('<br>')}</p>`);
      }
    }

    let html = out.join('\n');
    html = html.replace(/\u0000HB(\d+)\u0000/g, (_, idx) => rawHtmlBlocks[+idx] || '');
    html = html.replace(/\u0000CB(\d+)\u0000/g, (_, idx) => {
      const cb = codeBlocks[+idx] || { lang: '', code: '' };
      const cls = cb.lang ? ` class="language-${escHtml(cb.lang)}"` : '';
      return `<pre><code${cls}>${escHtml(cb.code)}</code></pre>`;
    });
    return html || '<p><br></p>';
  }

  // ==========================================================================
  // Exporters: HTML, TXT, PDF, Markdown
  // ==========================================================================

  function stripTempExportAttrs(rootEl) {
    rootEl.querySelectorAll('[data-df-measured-w],[data-df-measured-h]').forEach(el => {
      el.removeAttribute('data-df-measured-w');
      el.removeAttribute('data-df-measured-h');
    });
    rootEl.querySelectorAll('[contenteditable]').forEach(el => el.removeAttribute('contenteditable'));
  }

  function hasSiblingRichElements(container, codeSelector) {
    return Array.from(container.childNodes).some(node => {
      if (node.nodeType === Node.TEXT_NODE) return node.textContent.trim().length > 0;
      if (node.nodeType !== Node.ELEMENT_NODE) return false;
      if (node.matches && node.matches(codeSelector)) return false;
      const t = node.textContent.trim();
      return !!(t || node.querySelector('img, svg, canvas, table, hr, .doc-shape-container, .doc-custom-note, .onenote-sticky-note, .doc-chart-container, .doc-custom-line'));
    });
  }

  function saveAsHtml() {
    const isDocxActive = !!(window.DocEditor && window.DocEditor.isActive && window.DocEditor.isActive());
    const editor = $('#editor');
    if (!editor && !isDocxActive) return;
    const docTitle = getBaseName();
    let fullDoc = '';

    let workingRoot = buildActiveExportClone({ stripInteractiveUi: true, rasterizeCanvases: true }).clone;
    let docxMeta = isDocxActive ? (window.DocEditor.getSettings?.() || null) : null;
    if (isDocxActive) {
      workingRoot.querySelectorAll('img').forEach(ci => {
        if (!ci.style.width && ci.dataset?.dfMeasuredW) ci.style.width = `${ci.dataset.dfMeasuredW}px`;
      });
    }

    const codePre = !isDocxActive ? workingRoot.querySelector('pre.html-code-view') : null;
    const pageBg = resolvePageBackground(isDocxActive);
    const hasSiblings = codePre ? hasSiblingRichElements(workingRoot, 'pre.html-code-view') : false;
    const codePreHasRichFormatting = !!(codePre && (
      codePre.querySelector('strong, b, em, i, u, s, strike, del, sub, sup, mark, font, span, img, svg, table, ul, ol, h1, h2, h3, h4, h5, h6, [style]') ||
      codePre.style?.textAlign ||
      editor?.style?.color ||
      editor?.style?.fontFamily ||
      editor?.style?.fontSize
    ));

    if (codePre && !hasSiblings && !pageBg && !codePreHasRichFormatting) {
      fullDoc = codePre.textContent;
    } else {
      stripTempExportAttrs(workingRoot);
      let bodyInner = workingRoot.innerHTML;
      if (isDocxActive && docxMeta) {
        const hdr = (docxMeta.showHeader && docxMeta.header) ? `<header class="doc-page-header">${docxMeta.header}</header>` : '';
        const ftr = (docxMeta.showFooter && docxMeta.footer) ? `<footer class="doc-page-footer">${docxMeta.footer}</footer>` : '';
        bodyInner = `${hdr}${bodyInner}${ftr}`;
      }
      const cols = (!isDocxActive && editor?.dataset?.columns) ? editor.dataset.columns : '';
      const rootClass = cols ? ` class="cols-${cols}" data-columns="${cols}"` : '';
      const bgCss = pageBg ? `background-color:${pageBg};` : '';
      const edStyle = (!isDocxActive && editor)
        ? [
            bgCss,
            editor.style.color ? `color:${editor.style.color};` : '',
            editor.style.fontFamily ? `font-family:${editor.style.fontFamily};` : '',
            editor.style.fontSize ? `font-size:${editor.style.fontSize};` : '',
            editor.style.lineHeight ? `line-height:${editor.style.lineHeight};` : ''
          ].filter(Boolean).join('')
        : bgCss;

      fullDoc = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <meta name="docflow-generator" content="DocFlow">
  <title>${escHtml(docTitle)}</title>
  <style>
${DOCFLOW_PORTABLE_STYLES}
  </style>
</head>
<body${edStyle ? ` style="${escHtml(edStyle)}"` : ''}>
<div id="docflow-html-root"${rootClass}>
${bodyInner}
</div>
</body>
</html>`;
    }

    downloadBlob(new Blob([fullDoc], { type: 'text/html;charset=utf-8' }), docTitle + '.html');
    window.DocFlow.setModified(false);
    window.DocFlow.UI.Tabs.save();
    if (window.DocFlow && window.DocFlow.Recent) {
      window.DocFlow.Recent.updateContent(docTitle + '.html', fullDoc, new Blob([fullDoc]).size);
    }
    showToast('Saved as HTML', 'success');
  }

  function saveAsTxt() {
    const isDocxActive = !!(window.DocEditor && window.DocEditor.isActive && window.DocEditor.isActive());
    const editor = $('#editor');
    if (!editor && !isDocxActive) return;
    const docTitle = getBaseName();
    let txtContent = '';

    if (isDocxActive) {
      txtContent = window.DocEditor.getPlainText ? window.DocEditor.getPlainText() : '';
    } else {
      const codePre = editor.querySelector('pre.html-code-view, pre.md-code-view');
      if (codePre && !hasSiblingRichElements(editor, 'pre.html-code-view, pre.md-code-view')) {
        txtContent = codePre.textContent || '';
      } else {
        const cleaned = prepareExportClone(editor, { stripInteractiveUi: true, rasterizeCanvases: false }).clone;
        stripTempExportAttrs(cleaned);
        const probe = document.createElement('div');
        probe.style.cssText = 'position:fixed;left:-99999px;top:0;width:816px;visibility:hidden;opacity:0;pointer-events:none;white-space:normal;';
        probe.appendChild(cleaned);
        document.body.appendChild(probe);
        try {
          txtContent = probe.innerText || probe.textContent || '';
        } finally {
          probe.remove();
        }
      }
    }

    downloadBlob(new Blob([txtContent], { type: 'text/plain;charset=utf-8' }), docTitle + '.txt');
    window.DocFlow.setModified(false);
    window.DocFlow.UI.Tabs.save();
    if (window.DocFlow && window.DocFlow.Recent) {
      window.DocFlow.Recent.updateContent(docTitle + '.txt', txtContent, new Blob([txtContent]).size);
    }
    showToast('Saved as Plain Text', 'success');
  }

  function hasCustomInlineStyle(el) {
    if (!el || el.nodeType !== Node.ELEMENT_NODE) return false;
    const cls = typeof el.className === 'string' ? el.className : '';
    if (/\b(doc-|df-|slide-|onenote-|excel-|highlight)/.test(cls)) return true;
    const st = (el.getAttribute('style') || '').toLowerCase();
    if (!st) return !!(el.getAttribute('color') || el.getAttribute('bgcolor'));
    return /\b(color|background|background-color|font-size|font-family|text-decoration|text-align|line-height|margin-left|padding|border|position|left|top|float|transform|width|height|box-shadow|border-radius|column)\b/.test(st);
  }

  function isRichVisualElement(el) {
    if (!el || el.nodeType !== Node.ELEMENT_NODE) return false;
    const tag = el.tagName.toLowerCase();
    if (tag === 'svg' || tag === 'canvas') return true;
    return !!(el.matches && el.matches([
      '.doc-shape-container', '.doc-chart-container', '.chart-render-wrapper',
      '.doc-custom-note', '.doc-interactive-note', '.onenote-sticky-note',
      '.excel-floating-note', '.doc-note-card', '.doc-callout',
      '.doc-custom-line', '.doc-column-grid', '.doc-page-break',
      '.pptx-slide-wrapper', '.pptx-slide-card', '[data-columns]', '.cols-2', '.cols-3'
    ].join(', ')));
  }

  function serializeInlineMd(node) {
    if (!node) return '';
    if (node.nodeType === Node.TEXT_NODE) return node.textContent || '';
    if (node.nodeType !== Node.ELEMENT_NODE) return '';

    const tag = node.tagName.toLowerCase();
    if (tag === 'br') return '  \n';
    if (isRichVisualElement(node) || node.querySelector('svg, canvas, .doc-shape-container, .doc-custom-note, .onenote-sticky-note, .doc-chart-container')) {
      return node.outerHTML;
    }

    if (tag === 'img') {
      const st = (node.getAttribute('style') || '').toLowerCase();
      const hasCustomImgStyle = node.hasAttribute('width') || node.hasAttribute('height') ||
        /\b(width|height|position|left|top|float|transform|border|box-shadow|margin)\b/.test(st);
      if (hasCustomImgStyle) return node.outerHTML;
      const alt = (node.getAttribute('alt') || '').replace(/\]/g, '\\]');
      const src = node.getAttribute('src') || '';
      return `![${alt}](${src})`;
    }

    const inner = Array.from(node.childNodes).map(serializeInlineMd).join('');
    if (hasCustomInlineStyle(node)) return node.outerHTML;

    if (tag === 'strong' || tag === 'b') return inner ? `**${inner}**` : '';
    if (tag === 'em' || tag === 'i') return inner ? `*${inner}*` : '';
    if (tag === 's' || tag === 'strike' || tag === 'del') return inner ? `~~${inner}~~` : '';
    if (tag === 'code') return `\`${node.textContent || ''}\``;
    if (tag === 'a') {
      const href = node.getAttribute('href') || '';
      return `[${inner || href}](${href})`;
    }
    if (tag === 'u' || tag === 'sup' || tag === 'sub' || tag === 'mark' || tag === 'span' || tag === 'font') {
      return node.outerHTML;
    }
    return inner;
  }

  function isSimpleGfmTable(tbl) {
    if (hasCustomInlineStyle(tbl)) return false;
    const rows = Array.from(tbl.querySelectorAll('tr'));
    if (!rows.length) return false;
    for (const row of rows) {
      if (hasCustomInlineStyle(row)) return false;
      for (const cell of row.querySelectorAll('th, td')) {
        if (cell.hasAttribute('colspan') || cell.hasAttribute('rowspan')) return false;
        if (hasCustomInlineStyle(cell)) return false;
        if (cell.querySelector('table, img, svg, .doc-shape-container, .doc-custom-note, .doc-chart-container, span[style], font')) return false;
      }
    }
    return true;
  }

  function domToRichMarkdown(container, pageMeta = {}) {
    const chunks = [];
    let hasAbsoluteChildren = false;

    const pushBlock = (txt) => {
      if (txt !== undefined && txt !== null && String(txt).length > 0) chunks.push(String(txt));
    };

    const serializeBlock = (el) => {
      if (el.nodeType === Node.TEXT_NODE) {
        const t = el.textContent.trim();
        if (t) pushBlock(t);
        return;
      }
      if (el.nodeType !== Node.ELEMENT_NODE) return;

      const tag = el.tagName.toLowerCase();
      if (/\bposition\s*:\s*absolute\b/i.test(el.getAttribute('style') || '') || el.querySelector('[style*="position: absolute"], [style*="position:absolute"]')) {
        hasAbsoluteChildren = true;
      }

      if (tag === 'pre') {
        if (el.classList.contains('md-code-view')) {
          const hasRich = !!(el.querySelector('strong, b, em, i, u, s, strike, del, sub, sup, mark, font, span, img, svg, table, ul, ol, h1, h2, h3, h4, h5, h6, [style]') || el.style?.textAlign);
          if (hasRich) {
            pushBlock(el.outerHTML);
          } else {
            pushBlock(el.textContent || '');
          }
          return;
        }
        const codeTxt = el.textContent || '';
        pushBlock(`\`\`\`\n${codeTxt.replace(/\n$/, '')}\n\`\`\``);
        return;
      }

      if (el.classList?.contains('doc-page-break')) {
        pushBlock('<div class="doc-page-break" style="border:none;page-break-after:always;break-after:page;"></div>');
        return;
      }

      if (isRichVisualElement(el) || el.querySelector('.doc-shape-container, .doc-chart-container, .doc-custom-note, .onenote-sticky-note, .doc-custom-line, svg')) {
        pushBlock(el.outerHTML);
        return;
      }

      if (tag === 'hr') {
        if (hasCustomInlineStyle(el)) pushBlock(el.outerHTML);
        else pushBlock('---');
        return;
      }

      if (/^h[1-6]$/.test(tag)) {
        if (hasCustomInlineStyle(el) || el.querySelector('[style], font, u, mark, img')) {
          pushBlock(el.outerHTML);
        } else {
          const level = '#'.repeat(parseInt(tag.charAt(1), 10));
          pushBlock(`${level} ${Array.from(el.childNodes).map(serializeInlineMd).join('').trim()}`);
        }
        return;
      }

      if (tag === 'blockquote') {
        if (hasCustomInlineStyle(el) || el.querySelector('[style], font, table, img, svg')) {
          pushBlock(el.outerHTML);
        } else {
          const txt = Array.from(el.childNodes).map(serializeInlineMd).join('').trim();
          pushBlock(txt.split('\n').map(l => `> ${l}`).join('\n'));
        }
        return;
      }

      if (tag === 'ul' || tag === 'ol') {
        if (hasCustomInlineStyle(el) || el.querySelector('li[style], [style*="position"]')) {
          pushBlock(el.outerHTML);
        } else {
          const items = Array.from(el.children).filter(c => c.tagName.toLowerCase() === 'li');
          const lines = items.map((li, idx) => {
            const prefix = tag === 'ol' ? `${idx + 1}. ` : '- ';
            return prefix + Array.from(li.childNodes).map(serializeInlineMd).join('').trim();
          });
          pushBlock(lines.join('\n'));
        }
        return;
      }

      if (tag === 'table') {
        if (!isSimpleGfmTable(el)) {
          if (!el.style.borderCollapse) el.style.borderCollapse = 'collapse';
          el.querySelectorAll('th, td').forEach(cell => {
            if (!cell.style.border) cell.style.border = '1px solid #cbd5e1';
            if (!cell.style.padding) cell.style.padding = '6px 10px';
          });
          pushBlock(el.outerHTML);
        } else {
          const rows = Array.from(el.querySelectorAll('tr'));
          const grid = rows.map(r => Array.from(r.querySelectorAll('th, td')).map(c =>
            Array.from(c.childNodes).map(serializeInlineMd).join('').replace(/\s*\n\s*/g, ' ').replace(/\|/g, '\\|').trim()
          ));
          if (grid.length && grid[0].length) {
            const colCount = Math.max(...grid.map(r => r.length));
            const padRow = (r) => Array.from({ length: colCount }, (_, i) => r[i] || '').join(' | ');
            const mdRows = [`| ${padRow(grid[0])} |`, `| ${Array(colCount).fill('---').join(' | ')} |`];
            for (let i = 1; i < grid.length; i++) mdRows.push(`| ${padRow(grid[i])} |`);
            pushBlock(mdRows.join('\n'));
          }
        }
        return;
      }

      if (tag === 'img') {
        pushBlock(serializeInlineMd(el));
        return;
      }

      if (tag === 'p' || tag === 'div' || tag === 'section' || tag === 'article' || tag === 'header' || tag === 'footer') {
        if (hasCustomInlineStyle(el)) {
          pushBlock(el.outerHTML);
          return;
        }
        const onlyBlocks = tag === 'div' && Array.from(el.children).some(c => /^(p|div|h[1-6]|ul|ol|table|blockquote|pre|hr)$/i.test(c.tagName));
        if (onlyBlocks) {
          Array.from(el.childNodes).forEach(serializeBlock);
          return;
        }
        const inlineOut = Array.from(el.childNodes).map(serializeInlineMd).join('').trim();
        if (inlineOut) pushBlock(inlineOut);
        return;
      }

      pushBlock(serializeInlineMd(el));
    };

    Array.from(container.childNodes).forEach(serializeBlock);
    let bodyMd = chunks.join('\n\n').trim();

    const pageStyles = [];
    if (hasAbsoluteChildren) pageStyles.push('position:relative', 'min-height:420px');
    if (pageMeta.pageBg) pageStyles.push(`background-color:${pageMeta.pageBg}`, 'padding:20px 24px', 'border-radius:6px');
    if (pageMeta.columns && Number(pageMeta.columns) > 1) pageStyles.push(`column-count:${pageMeta.columns}`, 'column-gap:28px');

    if (pageStyles.length > 0 && bodyMd) {
      bodyMd = `<div data-docflow-page="1" style="${pageStyles.join(';')};">\n\n${bodyMd}\n\n</div>`;
    }
    return bodyMd;
  }

  function saveAsMarkdown() {
    const isDocxActive = !!(window.DocEditor && window.DocEditor.isActive && window.DocEditor.isActive());
    const editor = $('#editor');
    if (!editor && !isDocxActive) return;
    const docTitle = getBaseName();
    let md = '';

    let workingRoot = buildActiveExportClone({ stripInteractiveUi: true, rasterizeCanvases: true }).clone;

    stripTempExportAttrs(workingRoot);
    const mdPre = !isDocxActive ? workingRoot.querySelector('pre.md-code-view') : null;
    const pageBg = resolvePageBackground(isDocxActive);
    const columns = (!isDocxActive && editor?.dataset?.columns) ? editor.dataset.columns : '';
    const mdPreHasRichFormatting = !!(mdPre && (
      mdPre.querySelector('strong, b, em, i, u, s, strike, del, sub, sup, mark, font, span, img, svg, table, ul, ol, h1, h2, h3, h4, h5, h6, [style]') ||
      mdPre.style?.textAlign ||
      editor?.style?.color ||
      editor?.style?.fontFamily ||
      editor?.style?.fontSize
    ));

    if (mdPre && !hasSiblingRichElements(workingRoot, 'pre.md-code-view') && !pageBg && !columns && !mdPreHasRichFormatting) {
      md = mdPre.textContent || '';
    } else {
      md = domToRichMarkdown(workingRoot, { pageBg, columns });
    }

    const mdTrimmed = md.trim();
    downloadBlob(new Blob([mdTrimmed], { type: 'text/markdown;charset=utf-8' }), docTitle + '.md');
    window.DocFlow.setModified(false);
    window.DocFlow.UI.Tabs.save();
    if (window.DocFlow && window.DocFlow.Recent) {
      window.DocFlow.Recent.updateContent(docTitle + '.md', mdTrimmed, new Blob([mdTrimmed]).size);
    }
    showToast('Saved as Markdown (.md)', 'success');
  }

  async function exportAsPdf() {
    const editor = $('#editor');
    if (!editor) return;
    const docTitle = getBaseName();

    showToast('Preparing PDF export...', 'info');

    try {
      const cleanHtml = window.DocFlow.Find.getCleanHtml();

      const container = document.createElement('div');
      container.className = 'editor-page';
      container.style.cssText = 'width:816px;padding:72px;background:#ffffff;color:#1a1a1a;position:absolute;left:-9999px;top:0;min-height:auto;height:auto;box-shadow:none;';
      container.innerHTML = cleanHtml;
      document.body.appendChild(container);

      // Render with html2canvas
      const canvas = await window.html2canvas(container, {
        scale: 2,
        useCORS: true,
        allowTaint: false,
        backgroundColor: '#ffffff',
        logging: false
      });

      document.body.removeChild(container);

      const { jsPDF } = window.jspdf;
      const imgData = canvas.toDataURL('image/jpeg', 0.95);
      const pdf = new jsPDF('p', 'mm', 'a4');
      const imgWidth = 210;
      const pageHeight = 297;
      const imgHeight = (canvas.height * imgWidth) / canvas.width;

      let heightLeft = imgHeight;
      let position = 0;

      pdf.addImage(imgData, 'JPEG', 0, position, imgWidth, imgHeight);
      heightLeft -= pageHeight;

      while (heightLeft > 0) {
        position = heightLeft - imgHeight;
        pdf.addPage();
        pdf.addImage(imgData, 'JPEG', 0, position, imgWidth, imgHeight);
        heightLeft -= pageHeight;
      }

      pdf.save(docTitle + '.pdf');
      window.DocFlow.setModified(false);
      window.DocFlow.UI.Tabs.save();
      showToast('Exported document as PDF', 'success');
    } catch (err) {
      console.error(err);
      showToast('PDF export failed: ' + (err.message || 'Check for CORS-blocked external images'), 'error');
    }
  }

  // ==========================================================================
  // Exporters: Word (.docx), Excel (.xlsx), PowerPoint (.pptx)
  // Preserving Complete Document Formatting
  // ==========================================================================

  function buildActiveExportClone(opts = {}) {
    const isDocxActive = !!(window.DocEditor && window.DocEditor.isActive && window.DocEditor.isActive());
    const editor = $('#editor');
    if (isDocxActive) {
      const liveFlow = document.querySelector('#wordpageApp .doc-flow');
      const liveCanvasMap = Array.from(document.querySelectorAll('#wordpageApp .doc-flow canvas')).map(c => {
        try { return { src: c.toDataURL('image/png'), w: c.offsetWidth || c.width, h: c.offsetHeight || c.height }; }
        catch (_) { return null; }
      });
      const tmp = document.createElement('div');
      tmp.innerHTML = window.DocEditor.getContentHtml();
      Array.from(tmp.querySelectorAll('canvas')).forEach((cc, i) => {
        const snap = liveCanvasMap[i];
        if (snap && snap.src) {
          const img = document.createElement('img');
          img.src = snap.src;
          img.alt = 'Chart';
          img.className = ((cc.className || '') + ' df-rasterized-canvas').trim();
          img.style.cssText = `width:${Math.round(snap.w || 360)}px;height:${Math.round(snap.h || 220)}px;max-width:100%;display:block;`;
          cc.replaceWith(img);
        }
      });
      const res = prepareExportClone(tmp, { stripInteractiveUi: opts.stripInteractiveUi !== false, rasterizeCanvases: false });
      if (liveFlow) {
        const liveImgs = Array.from(document.querySelectorAll('#wordpageApp .doc-flow img'));
        Array.from(res.clone.querySelectorAll('img')).forEach((ci, idx) => {
          const li = liveImgs[idx];
          if (!li) return;
          const w = Math.round(li.offsetWidth || li.naturalWidth || 0);
          const h = Math.round(li.offsetHeight || li.naturalHeight || 0);
          if (w > 0 && h > 0) {
            ci.dataset.dfMeasuredW = String(w);
            ci.dataset.dfMeasuredH = String(h);
          }
        });
      }
      return { isDocxActive, clone: res.clone, html: res.clone.innerHTML };
    }
    const res = prepareExportClone(editor, opts);
    return { isDocxActive, clone: res.clone, html: res.clone.innerHTML };
  }

  async function saveAsDocx() {
    const isDocxActive = !!(window.DocEditor && window.DocEditor.isActive && window.DocEditor.isActive());
    const editor = $('#editor');
    if (!editor && !isDocxActive) return;
    const docTitle = getBaseName();

    showToast('Generating Word document (.docx)...', 'info');

    try {
      if (typeof window.JSZip === 'undefined') {
        throw new Error('JSZip library is required to create .docx files.');
      }

      const zip = new window.JSZip();
      const docxSettings = isDocxActive ? (window.DocEditor.getSettings?.() || null) : null;
      const pageBg = resolvePageBackground(isDocxActive);

      // 1. Lossless HTML snapshot (keeps shape SVGs, GIFs, notes, charts & styles for DocFlow reopen)
      const losslessExport = buildActiveExportClone({ stripInteractiveUi: false, rasterizeCanvases: true });
      stripTempExportAttrs(losslessExport.clone);
      const losslessHtml = losslessExport.clone.innerHTML || '<p><br></p>';

      // 2. Clean OOXML working DOM (strips interactive editor chrome, rasterizes charts/SVGs for Word)
      const ooxmlExport = buildActiveExportClone({ stripInteractiveUi: true, rasterizeCanvases: true });
      const tempDiv = ooxmlExport.clone;

      const xmlEsc = (str) => {
        if (!str) return '';
        return String(str)
          .replace(/&/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;')
          .replace(/"/g, '&quot;')
          .replace(/'/g, '&apos;');
      };

      const toHalfPoints = (sizeStr) => {
        if (!sizeStr) return null;
        const val = parseFloat(sizeStr);
        if (isNaN(val)) return null;
        if (/pt/i.test(sizeStr)) return Math.round(val * 2);
        if (/px/i.test(sizeStr)) return Math.round(val * 1.5);
        return Math.round(val * 2);
      };

      const mediaList = [];
      const registerDataUrlMedia = (src, fallbackW = 480, fallbackH = 320, el = null) => {
        if (!src || !src.startsWith('data:image/')) return null;
        const match = src.match(/^data:image\/([a-zA-Z0-9\+\-]+);base64,(.+)$/);
        if (!match) return null;
        let ext = match[1].toLowerCase().replace('svg+xml', 'svg').replace('jpeg', 'jpg');
        if (!['png', 'jpg', 'jpeg', 'gif', 'webp', 'svg'].includes(ext)) ext = 'png';
        const base64Data = match[2];
        const rId = 'rIdImg' + (mediaList.length + 1);
        const fileName = `image${mediaList.length + 1}.${ext}`;

        let wPx = el ? (parseFloat(el.dataset?.dfMeasuredW) || parseFloat(el.style?.width) || parseFloat(el.getAttribute('width')) || el.naturalWidth || fallbackW) : fallbackW;
        let hPx = el ? (parseFloat(el.dataset?.dfMeasuredH) || parseFloat(el.style?.height) || parseFloat(el.getAttribute('height')) || el.naturalHeight || fallbackH) : fallbackH;
        if (!wPx || isNaN(wPx) || wPx <= 0) wPx = fallbackW;
        if (!hPx || isNaN(hPx) || hPx <= 0) hPx = Math.round(wPx * (fallbackH / fallbackW));
        const maxWPx = 620;
        if (wPx > maxWPx) {
          hPx = Math.round(hPx * (maxWPx / wPx));
          wPx = maxWPx;
        }
        const cx = Math.max(457200, Math.round(wPx * 9525));
        const cy = Math.max(304800, Math.round(hPx * 9525));

        mediaList.push({ rId, fileName, ext, base64Data, cx, cy });
        return { rId, cx, cy };
      };

      // Rasterize inline SVG shapes/diagrams for external Word OOXML compatibility
      const svgShapes = Array.from(tempDiv.querySelectorAll('.doc-shape-container svg, svg'));
      for (const svgEl of svgShapes) {
        if (!svgEl.closest('body') && !tempDiv.contains(svgEl)) continue;
        const container = svgEl.closest('.doc-shape-container') || svgEl.parentElement;
        const w = parseFloat(container?.style?.width) || parseFloat(svgEl.getAttribute('width')) || 140;
        const h = parseFloat(container?.style?.height) || parseFloat(svgEl.getAttribute('height')) || 140;
        const pngB64 = await svgElementToPngBase64(svgEl, w, h);
        if (pngB64) {
          const repImg = document.createElement('img');
          repImg.src = `data:image/png;base64,${pngB64}`;
          repImg.alt = 'Shape';
          repImg.dataset.dfMeasuredW = String(Math.round(w));
          repImg.dataset.dfMeasuredH = String(Math.round(h));
          svgEl.replaceWith(repImg);
        }
      }

      const imgElements = Array.from(tempDiv.querySelectorAll('img'));
      for (const img of imgElements) {
        const meta = registerDataUrlMedia(img.getAttribute('src') || '', 420, 280, img);
        if (meta) {
          img.dataset.docxRid = meta.rId;
          img.dataset.docxCx = String(meta.cx);
          img.dataset.docxCy = String(meta.cy);
        }
      }

      const buildImageDrawingXml = (rId, cx, cy) => `
        <w:r>
          <w:drawing>
            <wp:inline distT="0" distB="0" distL="0" distR="0">
              <wp:extent cx="${cx}" cy="${cy}"/>
              <wp:docPr id="${Math.floor(Math.random() * 100000) + 10}" name="Picture"/>
              <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                  <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                    <pic:nvPicPr>
                      <pic:cNvPr id="0" name="Picture"/>
                      <pic:cNvPicPr/>
                    </pic:nvPicPr>
                    <pic:blipFill>
                      <a:blip r:embed="${rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>
                      <a:stretch><a:fillRect/></a:stretch>
                    </pic:blipFill>
                    <pic:spPr>
                      <a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
                      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                    </pic:spPr>
                  </pic:pic>
                </a:graphicData>
              </a:graphic>
            </wp:inline>
          </w:drawing>
        </w:r>`;

      function convertNodesToWml(container) {
        let wml = '';

        const processChildNodes = (parent) => {
          let inner = '';
          for (const node of parent.childNodes) {
            if (node.nodeType === Node.TEXT_NODE) {
              const txt = node.textContent;
              if (txt) {
                inner += `<w:r><w:t xml:space="preserve">${xmlEsc(txt)}</w:t></w:r>`;
              }
            } else if (node.nodeType === Node.ELEMENT_NODE) {
              const tag = node.tagName.toLowerCase();
              if (tag === 'br') {
                inner += `<w:r><w:br/></w:r>`;
              } else if (tag === 'img') {
                const rId = node.dataset.docxRid;
                if (rId) {
                  inner += buildImageDrawingXml(rId, node.dataset.docxCx || '4572000', node.dataset.docxCy || '3048000');
                }
              } else {
                const computed = node.style || {};
                const isBold = tag === 'strong' || tag === 'b' || computed.fontWeight === 'bold' || parseInt(computed.fontWeight, 10) >= 600;
                const isItalic = tag === 'em' || tag === 'i' || computed.fontStyle === 'italic';
                const isUnderline = tag === 'u' || (computed.textDecoration && computed.textDecoration.includes('underline'));
                const isStrike = tag === 's' || tag === 'strike' || tag === 'del' || (computed.textDecoration && computed.textDecoration.includes('line-through'));
                const isSup = tag === 'sup' || computed.verticalAlign === 'super';
                const isSub = tag === 'sub' || computed.verticalAlign === 'sub';
                const hexColor = toHexColor(computed.color || node.getAttribute('color'));
                const hexBg = toHexColor(computed.backgroundColor || (tag === 'mark' ? '#fef08a' : ''));
                const halfPts = toHalfPoints(computed.fontSize);
                const fontFamily = computed.fontFamily ? computed.fontFamily.replace(/['"]/g, '').split(',')[0].trim() : null;

                let rPr = '<w:rPr>';
                if (isBold) rPr += '<w:b/>';
                if (isItalic) rPr += '<w:i/>';
                if (isUnderline) rPr += '<w:u w:val="single"/>';
                if (isStrike) rPr += '<w:strike/>';
                if (isSup) rPr += '<w:vertAlign w:val="superscript"/>';
                else if (isSub) rPr += '<w:vertAlign w:val="subscript"/>';
                if (fontFamily) rPr += `<w:rFonts w:ascii="${xmlEsc(fontFamily)}" w:hAnsi="${xmlEsc(fontFamily)}"/>`;
                if (halfPts) rPr += `<w:sz w:val="${halfPts}"/>`;
                if (hexColor) rPr += `<w:color w:val="${hexColor}"/>`;
                if (hexBg) rPr += `<w:shd w:val="clear" w:color="auto" w:fill="${hexBg}"/>`;
                rPr += '</w:rPr>';

                const childRuns = processChildNodes(node);
                if (childRuns) {
                  inner += childRuns.replace(/<w:r>/g, `<w:r>${rPr}`);
                }
              }
            }
          }
          return inner;
        };

        const processBlock = (el) => {
          const tag = el.tagName ? el.tagName.toLowerCase() : '';

          if (el.classList?.contains('doc-page-break')) {
            return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
          }

          if (tag === 'hr' || el.classList?.contains('doc-custom-line')) {
            const bTop = el.style?.borderTop || el.style?.borderBottom || '';
            const bCol = toHexColor(el.style?.borderTopColor || el.style?.borderBottomColor || el.style?.backgroundColor || '#cbd5e1') || 'CBD5E1';
            const bStyle = /dashed/i.test(bTop) ? 'dashed' : (/dotted/i.test(bTop) ? 'dotted' : (/double/i.test(bTop) ? 'double' : 'single'));
            const pxMatch = bTop.match(/([\d.]+)\s*(px|pt)/i);
            const ptThick = pxMatch ? (pxMatch[2].toLowerCase() === 'pt' ? parseFloat(pxMatch[1]) : parseFloat(pxMatch[1]) * 0.75) : 1.5;
            const szEighths = Math.max(4, Math.min(48, Math.round(ptThick * 8)));
            return `<w:p><w:pPr><w:spacing w:before="80" w:after="80"/><w:pBdr><w:bottom w:val="${bStyle}" w:sz="${szEighths}" w:space="1" w:color="${bCol}"/></w:pBdr></w:pPr></w:p>`;
          }

          if (el.classList?.contains('doc-custom-note') || el.classList?.contains('doc-interactive-note') || el.classList?.contains('onenote-sticky-note') || el.classList?.contains('doc-callout')) {
            const bgFill = toHexColor(el.style?.backgroundColor) || (el.classList.contains('doc-callout') ? 'F0F9FF' : 'FEF9C3');
            const brdCol = toHexColor(el.style?.borderColor) || (el.classList.contains('doc-callout') ? '0284C7' : 'EAB308');
            const noteInner = processChildNodes(el) || `<w:r><w:t xml:space="preserve">${xmlEsc(el.innerText || '')}</w:t></w:r>`;
            return `
              <w:tbl>
                <w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr>
                <w:tr><w:tc>
                  <w:tcPr>
                    <w:shd w:val="clear" w:color="auto" w:fill="${bgFill}"/>
                    <w:tcBorders>
                      <w:top w:val="single" w:sz="8" w:space="0" w:color="${brdCol}"/>
                      <w:left w:val="single" w:sz="16" w:space="0" w:color="${brdCol}"/>
                      <w:bottom w:val="single" w:sz="8" w:space="0" w:color="${brdCol}"/>
                      <w:right w:val="single" w:sz="8" w:space="0" w:color="${brdCol}"/>
                    </w:tcBorders>
                  </w:tcPr>
                  <w:p>${noteInner}</w:p>
                </w:tc></w:tr>
              </w:tbl><w:p><w:r><w:t></w:t></w:r></w:p>`;
          }

          if (tag === 'table' || el.classList?.contains('excel-grid-table')) {
            let tblXml = '<w:tbl>';
            tblXml += `
              <w:tblPr>
                <w:tblW w:w="0" w:type="auto"/>
                <w:tblBorders>
                  <w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
                  <w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
                  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
                  <w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
                  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>
                  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>
                </w:tblBorders>
              </w:tblPr>`;

            const rows = Array.from(el.querySelectorAll('tr'));
            for (const row of rows) {
              tblXml += '<w:tr>';
              const cells = Array.from(row.querySelectorAll('th, td')).filter(c => !c.classList.contains('excel-corner') && !c.classList.contains('excel-row-hdr'));
              for (const cell of cells) {
                tblXml += '<w:tc>';
                const cellBg = toHexColor(cell.style.backgroundColor) || (cell.tagName.toLowerCase() === 'th' ? 'F1F5F9' : null);
                if (cellBg) {
                  tblXml += `<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="${cellBg}"/></w:tcPr>`;
                }
                const cellInner = processChildNodes(cell) || '<w:r><w:t></w:t></w:r>';
                tblXml += `<w:p>${cellInner}</w:p></w:tc>`;
              }
              tblXml += '</w:tr>';
            }
            tblXml += '</w:tbl>';
            return tblXml;
          }

          if (tag === 'ul' || tag === 'ol') {
            let listXml = '';
            const items = Array.from(el.querySelectorAll(':scope > li'));
            items.forEach((li, idx) => {
              const prefix = tag === 'ol' ? `${idx + 1}. ` : '• ';
              const liInner = processChildNodes(li);
              listXml += `<w:p><w:pPr><w:ind w:left="720"/></w:pPr><w:r><w:t xml:space="preserve">${prefix}</w:t></w:r>${liInner}</w:p>`;
            });
            return listXml;
          }

          let pPr = '<w:pPr>';
          if (/^h[1-6]$/.test(tag)) {
            const hNum = tag.charAt(1);
            pPr += `<w:pStyle w:val="Heading${hNum}"/>`;
          }
          const align = el.style?.textAlign;
          if (align === 'center') pPr += '<w:jc w:val="center"/>';
          else if (align === 'right') pPr += '<w:jc w:val="right"/>';
          else if (align === 'justify') pPr += '<w:jc w:val="both"/>';
          else if (align === 'left') pPr += '<w:jc w:val="left"/>';

          const pBg = toHexColor(el.style?.backgroundColor);
          if (pBg) pPr += `<w:shd w:val="clear" w:color="auto" w:fill="${pBg}"/>`;

          const toTwipsCss = (v) => {
            if (!v || v === '0' || v === '0px' || v === '0pt') return 0;
            const m = String(v).trim().match(/^(-?[\d.]+)\s*(pt|px)?$/i);
            if (!m) return null;
            const n = parseFloat(m[1]);
            if (isNaN(n)) return null;
            return Math.max(0, Math.round((m[2]?.toLowerCase() === 'px' ? n * 0.75 : n) * 20));
          };
          const befTw = toTwipsCss(el.style?.marginTop);
          const aftTw = toTwipsCss(el.style?.marginBottom);
          const lhVal = el.style?.lineHeight ? parseFloat(el.style.lineHeight) : NaN;
          if (befTw !== null || aftTw !== null || !isNaN(lhVal)) {
            pPr += '<w:spacing';
            if (befTw !== null) pPr += ` w:before="${befTw}"`;
            if (aftTw !== null) pPr += ` w:after="${aftTw}"`;
            if (!isNaN(lhVal)) pPr += ` w:line="${Math.round(lhVal * 240)}" w:lineRule="auto"`;
            pPr += '/>';
          }
          const bBotCol = toHexColor(el.style?.borderBottomColor);
          if (el.style?.borderBottomStyle && el.style.borderBottomStyle !== 'none' && bBotCol) {
            pPr += `<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="${bBotCol}"/></w:pBdr>`;
          }
          pPr += '</w:pPr>';

          const innerRuns = processChildNodes(el);
          return `<w:p>${pPr}${innerRuns}</w:p>`;
        };

        for (const child of container.childNodes) {
          if (child.nodeType === Node.ELEMENT_NODE) {
            wml += processBlock(child);
          } else if (child.nodeType === Node.TEXT_NODE && child.textContent.trim()) {
            wml += `<w:p><w:r><w:t xml:space="preserve">${xmlEsc(child.textContent)}</w:t></w:r></w:p>`;
          }
        }

        if (!wml) {
          wml = '<w:p><w:r><w:t></w:t></w:r></w:p>';
        }
        return wml;
      }

      const bodyWml = convertNodesToWml(tempDiv);

      mediaList.forEach(m => {
        zip.file(`word/media/${m.fileName}`, m.base64Data, { base64: true });
      });

      const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="html" ContentType="text/html"/>
  <Default Extension="json" ContentType="application/json"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="gif" ContentType="image/gif"/>
  <Default Extension="webp" ContentType="image/webp"/>
  <Default Extension="svg" ContentType="image/svg+xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;
      zip.file('[Content_Types].xml', contentTypes);

      zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`);

      let docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="htmlChunk" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk" Target="content.html"/>`;
      mediaList.forEach(m => {
        docRels += `\n  <Relationship Id="${m.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${m.fileName}"/>`;
      });
      docRels += '\n</Relationships>';
      zip.file('word/_rels/document.xml.rels', docRels);

      zip.file('word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>
        <w:sz w:val="24"/>
        <w:color w:val="1E293B"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:rPr>
      <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>
      <w:b/>
      <w:sz w:val="48"/>
      <w:color w:val="0F172A"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:rPr>
      <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>
      <w:b/>
      <w:sz w:val="36"/>
      <w:color w:val="1E293B"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:rPr>
      <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>
      <w:b/>
      <w:sz w:val="28"/>
      <w:color w:val="334155"/>
    </w:rPr>
  </w:style>
</w:styles>`);

      zip.file('word/docflow-meta.json', JSON.stringify({
        source: 'DocFlow',
        version: 2,
        pageBg: pageBg || '',
        docxSettings
      }));

      const fullHtmlDoc = `<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <title>${xmlEsc(docTitle)}</title>
  <style>
${DOCFLOW_PORTABLE_STYLES}
  </style>
</head>
<body${pageBg ? ` style="background-color:${xmlEsc(pageBg)};"` : ''}>
<div id="docflow-content-root">
${losslessHtml}
</div>
</body>
</html>`;
      zip.file('word/content.html', fullHtmlDoc);

      const pageWmm = Number(docxSettings?.config?.pageW) || 210;
      const pageHmm = Number(docxSettings?.config?.pageH) || 297;
      const pgWTwips = Math.round(pageWmm * 56.6929);
      const pgHTwips = Math.round(pageHmm * 56.6929);
      const pageHexBg = toHexColor(pageBg);
      const bgNodeXml = pageHexBg ? `<w:background w:color="${pageHexBg}"/>` : '';

      const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  ${bgNodeXml}
  <w:body>
    ${bodyWml}
    <w:sectPr>
      <w:pgSz w:w="${pgWTwips}" w:h="${pgHTwips}"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;
      zip.file('word/document.xml', documentXml);

      const blob = await zip.generateAsync({
        type: 'blob',
        mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      });

      downloadBlob(blob, docTitle + '.docx');
      window.DocFlow.setModified(false);
      window.DocFlow.UI.Tabs.save();
      if (window.DocFlow && window.DocFlow.Recent) {
        window.DocFlow.Recent.updateContent(docTitle + '.docx', losslessHtml, blob.size);
      }
      showToast('Saved as Word (.docx)', 'success');
    } catch (err) {
      console.error('Save as DOCX error:', err);
      showToast('Failed to save as DOCX: ' + err.message, 'error');
    }
  }

  function saveAsXlsx() {
    const editor = $('#editor');
    if (!editor) return;
    const docTitle = getBaseName();

    if (typeof window.XLSX === 'undefined') {
      showToast('Excel library (SheetJS) is not loaded', 'error');
      return;
    }

    try {
      showToast('Generating Excel workbook (.xlsx)...', 'info');
      const wb = window.XLSX.utils.book_new();

      const excelContainers = Array.from(editor.querySelectorAll('.excel-spreadsheet-container'));
      if (excelContainers.length > 0) {
        excelContainers.forEach((container, sIdx) => {
          let sheetName = `Sheet${sIdx + 1}`;
          const prev = container.previousElementSibling;
          if (prev && prev.tagName && /^h[1-6]$/i.test(prev.tagName) && prev.textContent) {
            const m = prev.textContent.match(/Sheet:\s*([^\n\r]+)/i);
            if (m && m[1]) sheetName = m[1].trim().slice(0, 31);
            else sheetName = prev.textContent.trim().slice(0, 31);
          }

          const gridTable = container.querySelector('.excel-grid-table');
          if (gridTable) {
            const trs = Array.from(gridTable.querySelectorAll('tbody tr'));
            const data = [];
            trs.forEach(tr => {
              const rowCells = Array.from(tr.querySelectorAll('td'));
              const rowData = rowCells.map(td => td.innerText ? td.innerText.trim() : '');
              data.push(rowData);
            });

            let maxCols = 0;
            data.forEach(r => {
              for (let i = r.length - 1; i >= 0; i--) {
                if (r[i] !== '') {
                  if (i + 1 > maxCols) maxCols = i + 1;
                  break;
                }
              }
            });
            maxCols = Math.max(1, maxCols);

            const trimmedData = [];
            for (let r = 0; r < data.length; r++) {
              trimmedData.push(data[r].slice(0, maxCols));
            }
            while (trimmedData.length > 1 && trimmedData[trimmedData.length - 1].every(v => v === '')) {
              trimmedData.pop();
            }

            const ws = window.XLSX.utils.aoa_to_sheet(trimmedData.length ? trimmedData : [['']]);
            window.XLSX.utils.book_append_sheet(wb, ws, sheetName);
          }
        });
      } else {
        const tables = Array.from(editor.querySelectorAll('table'));
        if (tables.length > 0) {
          tables.forEach((table, tIdx) => {
            const ws = window.XLSX.utils.table_to_sheet(table);
            const sheetName = `Sheet${tIdx + 1}`;
            window.XLSX.utils.book_append_sheet(wb, ws, sheetName);
          });
        } else {
          const text = (editor.innerText || '').trim();
          const lines = text.split('\n').filter(l => l.trim().length > 0);
          const aoa = lines.map(l => [l]);
          const ws = window.XLSX.utils.aoa_to_sheet(aoa.length ? aoa : [['']]);
          window.XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
        }
      }

      const wbout = window.XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      downloadBlob(new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), docTitle + '.xlsx');
      window.DocFlow.setModified(false);
      window.DocFlow.UI.Tabs.save();
      showToast('Saved as Excel (.xlsx)', 'success');
    } catch (err) {
      console.error('Save as XLSX error:', err);
      showToast('Failed to save as Excel: ' + err.message, 'error');
    }
  }

  async function saveAsPptx() {
    const editor = $('#editor');
    if (!editor) return;
    const docTitle = getBaseName();

    showToast('Generating PowerPoint presentation (.pptx)...', 'info');

    try {
      if (typeof window.JSZip === 'undefined') {
        throw new Error('JSZip library is required to create .pptx files.');
      }

      const zip = new window.JSZip();
      const xmlEsc = (str) => {
        if (!str) return '';
        return String(str)
          .replace(/&/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;')
          .replace(/"/g, '&quot;')
          .replace(/'/g, '&apos;');
      };

      const isRatio4x3 = document.body.classList.contains('ppt-standard-4-3') ||
        !!editor.querySelector('[data-slide-ratio="4:3"]');
      const slideCxEmu = isRatio4x3 ? 9144000 : 12192000;
      const slideCyEmu = 6858000;

      // 1. Lossless presentation HTML snapshot (retains exact slides, GIFs, SVG shapes, charts, sticky notes, tables, speaker notes)
      const losslessExport = prepareExportClone(editor, { stripInteractiveUi: false, rasterizeCanvases: true });
      stripTempExportAttrs(losslessExport.clone);
      const losslessPptHtml = losslessExport.clone.innerHTML || '';

      zip.file('ppt/docflow-meta.json', JSON.stringify({
        source: 'DocFlow',
        version: 2,
        slideRatio: isRatio4x3 ? '4:3' : '16:9'
      }));
      zip.file('ppt/docflow-presentation.html', `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${xmlEsc(docTitle)}</title></head><body><div id="docflow-pptx-root">${losslessPptHtml}</div></body></html>`);

      // 2. Standards-compliant OOXML generation for external PowerPoint / LibreOffice viewers
      const pptMediaList = [];
      const addPptMedia = (dataUrl) => {
        if (!dataUrl || !dataUrl.startsWith('data:image/')) return null;
        const m = dataUrl.match(/^data:image\/([a-zA-Z0-9\+\-]+);base64,(.+)$/);
        if (!m) return null;
        let ext = m[1].toLowerCase().replace('svg+xml', 'svg').replace('jpeg', 'jpg');
        if (!['png', 'jpg', 'jpeg', 'gif', 'webp', 'svg'].includes(ext)) ext = 'png';
        const fileName = `media${pptMediaList.length + 1}.${ext}`;
        pptMediaList.push({ fileName, ext, base64Data: m[2] });
        return fileName;
      };

      const toSlideBoxEmu = (liveEl, cardEl, cardRect, fallback) => {
        if (liveEl && cardEl) {
          try {
            const r = liveEl.getBoundingClientRect();
            const cw = cardRect.width || (isRatio4x3 ? 720 : 850);
            const ch = cardRect.height || 520;
            if (r.width > 2 && r.height > 2) {
              const rx = Math.max(0, (r.left - cardRect.left) / cw);
              const ry = Math.max(0, (r.top - cardRect.top) / ch);
              const rw = Math.min(1 - rx, Math.max(0.03, r.width / cw));
              const rh = Math.min(1 - ry, Math.max(0.03, r.height / ch));
              return {
                x: Math.round(rx * slideCxEmu),
                y: Math.round(ry * slideCyEmu),
                cx: Math.max(200000, Math.round(rw * slideCxEmu)),
                cy: Math.max(180000, Math.round(rh * slideCyEmu))
              };
            }
          } catch (_) {}
        }
        return fallback;
      };

      const buildRunParasXml = (el, defaultSz = 1800, defaultColor = '1E293B', defaultAlign = 'l') => {
        const alignMap = { center: 'ctr', right: 'r', justify: 'just', left: 'l' };
        const blockNodes = Array.from(el.querySelectorAll(':scope > p, :scope > div, :scope > h1, :scope > h2, :scope > h3, :scope > h4, :scope > li, :scope > blockquote'));
        const paras = blockNodes.length ? blockNodes : [el];
        let out = '';

        const extractRuns = (node, inherited = {}) => {
          let runsXml = '';
          for (const ch of node.childNodes) {
            if (ch.nodeType === Node.TEXT_NODE) {
              const txt = ch.textContent;
              if (txt) {
                const sz = inherited.sz || defaultSz;
                const col = inherited.color || defaultColor;
                const b = inherited.b ? 1 : 0;
                const i = inherited.i ? 1 : 0;
                const u = inherited.u ? ' u="sng"' : '';
                const strike = inherited.strike ? ' strike="sngStrike"' : '';
                const bl = inherited.baseline ? ` baseline="${inherited.baseline}"` : '';
                const ff = inherited.fontFamily ? `<a:latin typeface="${xmlEsc(inherited.fontFamily)}"/>` : '';
                const hl = inherited.bg ? `<a:highlight><a:srgbClr val="${inherited.bg}"/></a:highlight>` : '';
                runsXml += `<a:r><a:rPr lang="en-US" sz="${sz}" b="${b}" i="${i}"${u}${strike}${bl}><a:solidFill><a:srgbClr val="${col}"/></a:solidFill>${hl}${ff}</a:rPr><a:t>${xmlEsc(txt)}</a:t></a:r>`;
              }
            } else if (ch.nodeType === Node.ELEMENT_NODE) {
              const tag = ch.tagName.toLowerCase();
              if (tag === 'br') {
                runsXml += '<a:br/>';
                continue;
              }
              if (ch.matches && ch.matches('img, svg, canvas, table, .doc-shape-container, .doc-chart-container, .doc-custom-note, .onenote-sticky-note, .slide-quick-action-bar, .slide-speaker-notes')) {
                continue;
              }
              const st = ch.style || {};
              const nextState = {
                b: inherited.b || tag === 'strong' || tag === 'b' || st.fontWeight === 'bold' || parseInt(st.fontWeight, 10) >= 600,
                i: inherited.i || tag === 'em' || tag === 'i' || st.fontStyle === 'italic',
                u: inherited.u || tag === 'u' || (st.textDecoration && st.textDecoration.includes('underline')),
                strike: inherited.strike || tag === 's' || tag === 'strike' || tag === 'del' || (st.textDecoration && st.textDecoration.includes('line-through')),
                baseline: (tag === 'sup' || st.verticalAlign === 'super') ? 30000 : ((tag === 'sub' || st.verticalAlign === 'sub') ? -25000 : inherited.baseline),
                color: toHexColor(st.color || ch.getAttribute('color')) || inherited.color,
                bg: toHexColor(st.backgroundColor || (tag === 'mark' ? '#fef08a' : '')) || inherited.bg,
                sz: st.fontSize ? Math.max(800, Math.min(7200, Math.round(parseFloat(st.fontSize) * (/pt/i.test(st.fontSize) ? 100 : 75)))) : inherited.sz,
                fontFamily: st.fontFamily ? st.fontFamily.replace(/['"]/g, '').split(',')[0].trim() : inherited.fontFamily
              };
              runsXml += extractRuns(ch, nextState);
            }
          }
          return runsXml;
        };

        paras.forEach(pNode => {
          const al = alignMap[pNode.style?.textAlign] || defaultAlign;
          const baseSz = (/^h1$/i.test(pNode.tagName) ? 2800 : /^h2$/i.test(pNode.tagName) ? 2400 : defaultSz);
          const baseColor = toHexColor(pNode.style?.color) || defaultColor;
          const rXml = extractRuns(pNode, {
            b: /^h[1-4]$/i.test(pNode.tagName),
            color: baseColor,
            sz: baseSz
          });
          if (rXml) out += `<a:p><a:pPr algn="${al}"/>${rXml}</a:p>`;
        });

        return out || '<a:p><a:endParaRPr lang="en-US" sz="1800"/></a:p>';
      };

      const liveSlideWrappers = Array.from(editor.querySelectorAll('.pptx-slide-wrapper, .pptx-slide-card')).filter((el, _, arr) => {
        if (el.classList.contains('pptx-slide-wrapper')) return true;
        return !arr.some(other => other !== el && other.contains(el));
      });

      const slidesBuildData = [];

      if (liveSlideWrappers.length > 0) {
        for (let idx = 0; idx < liveSlideWrappers.length; idx++) {
          const wrap = liveSlideWrappers[idx];
          const card = wrap.classList.contains('pptx-slide-card') ? wrap : (wrap.querySelector('.pptx-slide-card') || wrap);
          const cardRect = card.getBoundingClientRect();
          const slideRels = [];
          let shapeId = 2;
          let spTreeShapesXml = '';

          // Slide background (solid color, gradient primary color, or data image)
          const rawBg = card.style?.backgroundImage || card.style?.background || '';
          const bgUrlMatch = rawBg.match(/url\(["']?(data:image\/[^"')]+)["']?\)/i);
          let bgColorHex = toHexColor(card.style?.backgroundColor);
          if (!bgColorHex && rawBg) {
            const gradHex = rawBg.match(/#[0-9a-fA-F]{3,8}|rgb\([^)]+\)/);
            if (gradHex) bgColorHex = toHexColor(gradHex[0]);
          }
          let bgXml = `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${bgColorHex || 'FFFFFF'}"/></a:solidFill></p:bgPr></p:bg>`;
          if (bgUrlMatch) {
            const mediaName = addPptMedia(bgUrlMatch[1]);
            if (mediaName) {
              const rId = `rIdMedia${slideRels.length + 2}`;
              slideRels.push({ rId, type: 'image', target: `../media/${mediaName}` });
              bgXml = `<p:bg><p:bgPr><a:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:bgPr></p:bg>`;
            }
          }

          const handledEls = new Set();

          // A. Images, animated GIFs & Chart canvases
          const visualCharts = Array.from(card.querySelectorAll('.doc-chart-container'));
          for (const chEl of visualCharts) {
            handledEls.add(chEl);
            const canvas = chEl.querySelector('canvas');
            let chartDataUrl = '';
            try { if (canvas && canvas.width > 0) chartDataUrl = canvas.toDataURL('image/png'); } catch (_) {}
            if (chartDataUrl) {
              const mediaName = addPptMedia(chartDataUrl);
              if (mediaName) {
                const rId = `rIdMedia${slideRels.length + 2}`;
                slideRels.push({ rId, type: 'image', target: `../media/${mediaName}` });
                const box = toSlideBoxEmu(chEl, card, cardRect, { x: 1000000, y: 1800000, cx: 4500000, cy: 3000000 });
                spTreeShapesXml += `
                  <p:pic>
                    <p:nvPicPr><p:cNvPr id="${shapeId++}" name="Chart"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
                    <p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
                    <p:spPr><a:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${box.cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                  </p:pic>`;
              }
            }
          }

          const imgEls = Array.from(card.querySelectorAll('img')).filter(im => !visualCharts.some(c => c.contains(im)) && !im.closest('.slide-quick-action-bar'));
          for (const im of imgEls) {
            handledEls.add(im);
            const mediaName = addPptMedia(im.getAttribute('src') || '');
            if (!mediaName) continue;
            const rId = `rIdMedia${slideRels.length + 2}`;
            slideRels.push({ rId, type: 'image', target: `../media/${mediaName}` });
            const box = toSlideBoxEmu(im, card, cardRect, { x: 1200000, y: 1800000, cx: 4200000, cy: 2800000 });
            spTreeShapesXml += `
              <p:pic>
                <p:nvPicPr><p:cNvPr id="${shapeId++}" name="Image"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
                <p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
                <p:spPr><a:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${box.cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
              </p:pic>`;
          }

          // B. SVG Shapes & custom lines
          const shapeEls = Array.from(card.querySelectorAll('.doc-shape-container, .doc-custom-line'));
          for (const shEl of shapeEls) {
            if (shEl.classList.contains('doc-custom-note') || shEl.classList.contains('onenote-sticky-note')) continue;
            handledEls.add(shEl);
            const box = toSlideBoxEmu(shEl, card, cardRect, { x: 1500000, y: 2000000, cx: 1600000, cy: 1600000 });
            const svg = shEl.querySelector('svg');
            let placed = false;
            if (svg) {
              const pngB64 = await svgElementToPngBase64(svg, parseFloat(shEl.style?.width) || 120, parseFloat(shEl.style?.height) || 120);
              if (pngB64) {
                const mediaName = addPptMedia(`data:image/png;base64,${pngB64}`);
                if (mediaName) {
                  const rId = `rIdMedia${slideRels.length + 2}`;
                  slideRels.push({ rId, type: 'image', target: `../media/${mediaName}` });
                  spTreeShapesXml += `
                    <p:pic>
                      <p:nvPicPr><p:cNvPr id="${shapeId++}" name="Shape"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
                      <p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
                      <p:spPr><a:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${box.cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                    </p:pic>`;
                  placed = true;
                }
              }
            }
            const shapeTxtEl = shEl.querySelector('.doc-shape-text-editor') || (!svg ? shEl : null);
            const shapeTxt = shapeTxtEl ? shapeTxtEl.innerText?.trim() : '';
            if (!placed || shapeTxt) {
              const fillHex = placed ? null : (toHexColor(shEl.style?.backgroundColor) || 'EA580C');
              const fillXml = fillHex ? `<a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill>` : '<a:noFill/>';
              const txXml = shapeTxt ? buildRunParasXml(shapeTxtEl, 1600, '0F172A', 'ctr') : '<a:p><a:endParaRPr lang="en-US" sz="1600"/></a:p>';
              spTreeShapesXml += `
                <p:sp>
                  <p:nvSpPr><p:cNvPr id="${shapeId++}" name="ShapeBox"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                  <p:spPr><a:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${box.cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fillXml}</p:spPr>
                  <p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/>${txXml}</p:txBody>
                </p:sp>`;
            }
          }

          // C. Sticky Notes & Callouts
          const noteEls = Array.from(card.querySelectorAll('.doc-custom-note, .doc-interactive-note, .onenote-sticky-note, .doc-callout'));
          for (const nEl of noteEls) {
            handledEls.add(nEl);
            const box = toSlideBoxEmu(nEl, card, cardRect, { x: 2000000, y: 1800000, cx: 2800000, cy: 2000000 });
            const nFill = toHexColor(nEl.style?.backgroundColor) || 'FEF9C3';
            const nBrd = toHexColor(nEl.style?.borderColor) || 'EAB308';
            const bodyClone = nEl.cloneNode(true);
            bodyClone.querySelectorAll('.doc-note-close-btn, .excel-note-close-btn, .doc-note-tools, .doc-note-colors').forEach(x => x.remove());
            const noteTx = buildRunParasXml(bodyClone, 1400, '1E293B', 'l');
            spTreeShapesXml += `
              <p:sp>
                <p:nvSpPr><p:cNvPr id="${shapeId++}" name="StickyNote"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                <p:spPr>
                  <a:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${box.cy}"/></a:xfrm>
                  <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
                  <a:solidFill><a:srgbClr val="${nFill}"/></a:solidFill>
                  <a:ln w="19050"><a:solidFill><a:srgbClr val="${nBrd}"/></a:solidFill></a:ln>
                </p:spPr>
                <p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${noteTx}</p:txBody>
              </p:sp>`;
          }

          // D. Native OOXML Tables
          const tblEls = Array.from(card.querySelectorAll('table')).filter(t => !visualCharts.some(c => c.contains(t)));
          for (const tbl of tblEls) {
            handledEls.add(tbl);
            const box = toSlideBoxEmu(tbl, card, cardRect, { x: 838200, y: 1800000, cx: slideCxEmu - 1676400, cy: 2600000 });
            const rows = Array.from(tbl.querySelectorAll('tr'));
            if (!rows.length) continue;
            const colCount = Math.max(1, ...rows.map(r => r.querySelectorAll('th, td').length));
            const colW = Math.round(box.cx / colCount);
            const rowH = Math.max(300000, Math.round(box.cy / rows.length));
            let gridColsXml = '';
            for (let c = 0; c < colCount; c++) gridColsXml += `<a:gridCol w="${colW}"/>`;
            let trXml = '';
            rows.forEach(r => {
              trXml += `<a:tr h="${rowH}">`;
              const cells = Array.from(r.querySelectorAll('th, td'));
              for (let c = 0; c < colCount; c++) {
                const cell = cells[c];
                const cellFill = cell ? (toHexColor(cell.style?.backgroundColor) || (cell.tagName === 'TH' ? 'F1F5F9' : 'FFFFFF')) : 'FFFFFF';
                const cellColor = cell ? (toHexColor(cell.style?.color) || '1E293B') : '1E293B';
                const cellParas = cell ? buildRunParasXml(cell, 1400, cellColor, 'l') : '<a:p><a:endParaRPr lang="en-US" sz="1400"/></a:p>';
                trXml += `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${cellParas}</a:txBody><a:tcPr><a:lnL w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnL><a:lnR w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnR><a:lnT w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnT><a:lnB w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnB><a:solidFill><a:srgbClr val="${cellFill}"/></a:solidFill></a:tcPr></a:tc>`;
              }
              trXml += '</a:tr>';
            });
            spTreeShapesXml += `
              <p:graphicFrame>
                <p:nvGraphicFramePr><p:cNvPr id="${shapeId++}" name="Table"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>
                <p:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${box.cy}"/></p:xfrm>
                <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>${gridColsXml}</a:tblGrid>${trXml}</a:tbl></a:graphicData></a:graphic>
              </p:graphicFrame>`;
          }

          // E. Text containers, cards, free text boxes & flow text
          const textContainers = Array.from(card.querySelectorAll('.pptx-slide-title, .ppt-free-text, .ppt-flow-line, .slide-title-box, .slide-content-box, .slide-freeform-rect, .slide-nested-card, :scope > p, :scope > h1, :scope > h2, :scope > h3, :scope > h4, :scope > ul, :scope > ol, :scope > div:not(.pptx-slide-header):not(.pptx-slide-body), .pptx-slide-body'));
          const emittedContainers = [];
          for (const tc of textContainers) {
            if (tc.closest('.slide-quick-action-bar, .slide-speaker-notes, .doc-custom-note, .onenote-sticky-note, .doc-shape-container, .doc-chart-container, table')) continue;
            if (emittedContainers.some(p => p.contains(tc) || tc.contains(p))) continue;
            if (tc.classList.contains('slide-placeholder-text')) continue;
            const txtCheck = (tc.innerText || '').trim();
            if (!txtCheck) continue;
            emittedContainers.push(tc);

            const isTitle = tc.classList.contains('pptx-slide-title') || tc.classList.contains('slide-title-box') || /^h[12]$/i.test(tc.tagName);
            const fallbackBox = isTitle
              ? { x: 838200, y: 457200, cx: slideCxEmu - 1676400, cy: 1000000 }
              : { x: 838200, y: 1650000, cx: slideCxEmu - 1676400, cy: 4200000 };
            const box = toSlideBoxEmu(tc, card, cardRect, fallbackBox);
            const boxFill = toHexColor(tc.style?.backgroundColor);
            const boxBrd = toHexColor(tc.style?.borderColor);
            const fillXml = boxFill ? `<a:solidFill><a:srgbClr val="${boxFill}"/></a:solidFill>` : '';
            const lnXml = boxBrd ? `<a:ln w="12700"><a:solidFill><a:srgbClr val="${boxBrd}"/></a:solidFill></a:ln>` : '';
            const txXml = buildRunParasXml(tc, isTitle ? 2800 : 1800, toHexColor(tc.style?.color) || '0F172A', 'l');
            spTreeShapesXml += `
              <p:sp>
                <p:nvSpPr><p:cNvPr id="${shapeId++}" name="TextBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${box.cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fillXml}${lnXml}</p:spPr>
                <p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${txXml}</p:txBody>
              </p:sp>`;
          }

          // Transition & speaker notes
          const trName = wrap.dataset?.transition || 'none';
          const transitionXml = (trName && trName !== 'none') ? '<p:transition><p:fade/></p:transition>' : '';
          const notesEl = wrap.querySelector('.slide-speaker-notes');
          const notesText = notesEl ? (notesEl.innerText || notesEl.value || '').trim() : '';

          slidesBuildData.push({ bgXml, spTreeShapesXml, transitionXml, slideRels, notesText });
        }
      } else {
        const text = editor.innerText.trim() || docTitle;
        const chunks = text.split('\n\n').filter(Boolean);
        if (!chunks.length) chunks.push(docTitle);
        chunks.forEach((chunk, cIdx) => {
          const lines = chunk.split('\n').filter(Boolean);
          const title = lines[0] || `Slide ${cIdx + 1}`;
          const bodyText = lines.slice(1).join('\n');
          const spTreeShapesXml = `
            <p:sp>
              <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="838200" y="508000"/><a:ext cx="${slideCxEmu - 1676400}" cy="1143000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
              <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="3200" b="1"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill></a:rPr><a:t>${xmlEsc(title)}</a:t></a:r></a:p></p:txBody>
            </p:sp>
            ${bodyText ? `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="838200" y="1800000"/><a:ext cx="${slideCxEmu - 1676400}" cy="4400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"><a:solidFill><a:srgbClr val="1E293B"/></a:solidFill></a:rPr><a:t>${xmlEsc(bodyText)}</a:t></a:r></a:p></p:txBody></p:sp>` : ''}`;
          slidesBuildData.push({
            bgXml: '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></p:bgPr></p:bg>',
            spTreeShapesXml,
            transitionXml: '',
            slideRels: [],
            notesText: ''
          });
        });
      }

      if (!slidesBuildData.length) {
        slidesBuildData.push({
          bgXml: '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></p:bgPr></p:bg>',
          spTreeShapesXml: '',
          transitionXml: '',
          slideRels: [],
          notesText: ''
        });
      }

      pptMediaList.forEach(m => {
        zip.file(`ppt/media/${m.fileName}`, m.base64Data, { base64: true });
      });

      let ct = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="html" ContentType="text/html"/>
  <Default Extension="json" ContentType="application/json"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="gif" ContentType="image/gif"/>
  <Default Extension="webp" ContentType="image/webp"/>
  <Default Extension="svg" ContentType="image/svg+xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>`;
      slidesBuildData.forEach((sd, idx) => {
        ct += `\n  <Override PartName="/ppt/slides/slide${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
        if (sd.notesText) {
          ct += `\n  <Override PartName="/ppt/notesSlides/notesSlide${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`;
        }
      });
      ct += '\n</Types>';
      zip.file('[Content_Types].xml', ct);

      zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`);

      let sldIdLst = '';
      slidesBuildData.forEach((_, idx) => {
        sldIdLst += `<p:sldId id="${256 + idx}" r:id="rId${idx + 2}"/>`;
      });
      const sldSzTag = isRatio4x3
        ? '<p:sldSz cx="9144000" cy="6858000" type="screen4x3"/>'
        : '<p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>';
      zip.file('ppt/presentation.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>${sldIdLst}</p:sldIdLst>
  ${sldSzTag}
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`);

      let presRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>`;
      slidesBuildData.forEach((_, idx) => {
        presRels += `\n  <Relationship Id="rId${idx + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${idx + 1}.xml"/>`;
      });
      presRels += '\n</Relationships>';
      zip.file('ppt/_rels/presentation.xml.rels', presRels);

      zip.file('ppt/slideMasters/slideMaster1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:grpSpPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>`);
      zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`);
      zip.file('ppt/slideLayouts/slideLayout1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:grpSpPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
</p:sldLayout>`);
      zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`);

      slidesBuildData.forEach((sd, idx) => {
        const slideNum = idx + 1;
        const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    ${sd.bgXml}
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:grpSpPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      ${sd.spTreeShapesXml}
    </p:spTree>
  </p:cSld>
  ${sd.transitionXml}
</p:sld>`;
        zip.file(`ppt/slides/slide${slideNum}.xml`, slideXml);

        let slideRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`;
        sd.slideRels.forEach(sr => {
          slideRelsXml += `\n  <Relationship Id="${sr.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${sr.target}"/>`;
        });
        if (sd.notesText) {
          const notesRelId = `rIdMedia${sd.slideRels.length + 2}`;
          slideRelsXml += `\n  <Relationship Id="${notesRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide${slideNum}.xml"/>`;
          zip.file(`ppt/notesSlides/notesSlide${slideNum}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:grpSpPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${xmlEsc(sd.notesText)}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld>
</p:notes>`);
        }
        slideRelsXml += '\n</Relationships>';
        zip.file(`ppt/slides/_rels/slide${slideNum}.xml.rels`, slideRelsXml);
      });

      const blob = await zip.generateAsync({
        type: 'blob',
        mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
      });

      downloadBlob(blob, docTitle + '.pptx');
      window.DocFlow.setModified(false);
      window.DocFlow.UI.Tabs.save();
      if (window.DocFlow && window.DocFlow.Recent) {
        window.DocFlow.Recent.updateContent(docTitle + '.pptx', losslessPptHtml, blob.size);
      }
      showToast('Saved as PowerPoint (.pptx)', 'success');
    } catch (err) {
      console.error('Save as PPTX error:', err);
      showToast('Failed to save as PPTX: ' + err.message, 'error');
    }
  }

  // ==========================================================================
  // File IO Setup & Listeners
  // ==========================================================================

  function initFileIO() {
    const openBtn = $('#openBtn');
    const fileInput = $('#fileInput');
    const saveBtn = $('#saveBtn');
    const saveDropdown = $('#saveDropdown');

    if (openBtn && fileInput) {
      openBtn.addEventListener('click', () => fileInput.click());
      fileInput.addEventListener('change', async e => {
        if (e.target.files) {
          const files = Array.from(e.target.files);
          fileInput.value = '';
          for (const f of files) {
            await handleFile(f);
          }
        }
      });
    }

    // Save Dropdown Toggle
    if (saveBtn && saveDropdown) {
      saveBtn.addEventListener('click', e => {
        e.stopPropagation();
        saveDropdown.classList.toggle('show');
      });

      document.addEventListener('click', e => {
        if (!saveDropdown.contains(e.target) && e.target !== saveBtn && !saveBtn.contains(e.target)) {
          saveDropdown.classList.remove('show');
        }
      });

      $$('[data-save]').forEach(btn => {
        btn.addEventListener('click', () => {
          const saveType = btn.dataset.save;
          saveDropdown.classList.remove('show');

          if (saveType === 'merge') {
            window.DocFlow.PDF.openMergeModal();
            return;
          }

          if (window.DocFlow.currentMode !== 'edit') {
            showToast('Open a document in edit mode to save', 'warning');
            return;
          }

          if (saveType === 'docx') saveAsDocx();
          else if (saveType === 'xlsx') saveAsXlsx();
          else if (saveType === 'pptx') saveAsPptx();
          else if (saveType === 'html') saveAsHtml();
          else if (saveType === 'txt') saveAsTxt();
          else if (saveType === 'pdf') exportAsPdf();
          else if (saveType === 'md') saveAsMarkdown();
        });
      });
    }

    // Print button
    $('#printBtn')?.addEventListener('click', () => {
      if (window.DocFlow.currentMode === 'empty') {
        showToast('Open a document first to print', 'info');
        return;
      }
      if (window.DocFlow.triggerPrint) window.DocFlow.triggerPrint();
      else window.print();
    });

    // Global Document Drag & Drop
    const dropZone = $('#dropZone');
    const emptyState = $('#emptyState');

    if (dropZone && fileInput) {
      dropZone.addEventListener('click', () => fileInput.click());
    }

    let globalDragCounter = 0;

    document.addEventListener('dragenter', e => {
      const types = e.dataTransfer ? Array.from(e.dataTransfer.types || []) : [];
      if (!types.includes('Files')) return;

      // In edit mode, allow image dropping directly without showing fullscreen dropzone
      if (window.DocFlow.currentMode === 'edit') return;

      globalDragCounter++;
      dropZone?.classList.add('dragover');
      if (emptyState && window.DocFlow.currentMode !== 'empty') {
        emptyState.classList.remove('hidden');
        emptyState.style.background = 'rgba(0,0,0,0.75)';
        emptyState.style.zIndex = '50';
      }
    });

    document.addEventListener('dragleave', e => {
      if (window.DocFlow.currentMode === 'edit') return;
      globalDragCounter--;
      if (globalDragCounter <= 0) {
        globalDragCounter = 0;
        dropZone?.classList.remove('dragover');
        if (emptyState && window.DocFlow.currentMode !== 'empty') {
          emptyState.classList.add('hidden');
          emptyState.style.background = '';
          emptyState.style.zIndex = '';
        }
      }
    });

    document.addEventListener('dragover', e => {
      const types = e.dataTransfer ? Array.from(e.dataTransfer.types || []) : [];
      if (!types.includes('Files')) return;
      e.preventDefault();
    });

    document.addEventListener('drop', e => {
      if (window.DocFlow.currentMode === 'edit') return;
      e.preventDefault();
      globalDragCounter = 0;
      dropZone?.classList.remove('dragover');

      if (emptyState && window.DocFlow.currentMode !== 'empty') {
        emptyState.classList.add('hidden');
        emptyState.style.background = '';
        emptyState.style.zIndex = '';
      }

      if (e.target.closest && e.target.closest('.modal-overlay')) return;

      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
        const files = Array.from(e.dataTransfer.files).slice(0, 10);
        (async () => {
          for (const f of files) {
            await handleFile(f);
          }
        })();
      }
    });
  }

  // Export module
  window.DocFlow = window.DocFlow || {};
  window.DocFlow.FileIO = {
    initFileIO,
    handleFile,
    saveAsDocx,
    saveAsXlsx,
    saveAsPptx,
    saveAsHtml,
    saveAsTxt,
    saveAsMarkdown,
    exportAsPdf,
    excelToHtml,
    createBlankExcelGrid,
    parseExcelCoord,
    getExcelColLetter,
    docxToHtml,
    pptxToHtml,
    createBlankPresentation,
    basicMarkdownToHtml,
    domToRichMarkdown,
    importHtmlDocumentToEditorHtml
  };

})(window);
