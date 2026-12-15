/**
 * DocFlow — Main Application Controller & State Coordinator
 */

(function (window) {
  'use strict';

  const { $, $$, escHtml, showToast, openModal, closeModal } = window.DocFlow.UI;

  // Templates Definitions
  // Format-Specific Templates Suites (Issue 6: Dynamic auto-changing templates by format)
  const FORMAT_TEMPLATES = {
    docx: [
      {
        id: 'blank',
        name: 'Blank Document',
        icon: 'fa-file-word',
        content: '<p><br></p>'
      },
      {
        id: 'letter',
        name: 'Formal Letter',
        icon: 'fa-envelope',
        content: `<h1>[Your Name]</h1>\n<p>[Your Address]<br>[City, State, ZIP Code]<br>[Your Email] | [Your Phone]</p>\n<p>[Date]</p>\n<p>[Recipient Name]<br>[Recipient Title]<br>[Company Name]<br>[Company Address]<br>[City, State, ZIP]</p>\n<p>Dear [Recipient Name],</p>\n<p>[Opening paragraph stating the purpose of the letter]</p>\n<p>[Body paragraph providing necessary details, context, and information]</p>\n<p>[Closing paragraph with a clear call to action or next steps]</p>\n<p>Sincerely,<br><br><strong>[Your Name]</strong><br>[Your Title]</p>`
      },
      {
        id: 'resume',
        name: 'Modern Resume',
        icon: 'fa-user-tie',
        content: `<h1>[Your Full Name]</h1>\n<p>[Email Address] | [Phone Number] | [LinkedIn Profile] | [City, Country]</p>\n<hr>\n<h2>Professional Summary</h2>\n<p>[Concise overview highlighting key expertise, accomplishments, and career goals.]</p>\n<h2>Work Experience</h2>\n<h3>[Job Title] — [Company Name]</h3>\n<p><em>[Month, Year] – [Present]</em> | [Location]</p>\n<ul>\n  <li>[Spearheaded project with measurable outcomes]</li>\n  <li>[Collaborated with cross-functional teams to achieve strategic goals]</li>\n  <li>[Optimized workflows resulting in increased performance]</li>\n</ul>\n<h2>Education</h2>\n<h3>[Degree Name] — [University Name]</h3>\n<p><em>[Graduation Year]</em> | [Location]</p>\n<h2>Skills</h2>\n<p>[Skill 1] &bull; [Skill 2] &bull; [Skill 3] &bull; [Skill 4] &bull; [Skill 5]</p>`
      },
      {
        id: 'report',
        name: 'Project Report',
        icon: 'fa-chart-bar',
        content: `<h1>[Project Report Title]</h1>\n<p><em>Author: [Author Name]<br>Date: [Date]<br>Status: Draft</em></p>\n<hr>\n<h2>1. Executive Summary</h2>\n<p>[High-level overview of objectives, findings, and recommended actions.]</p>\n<h2>2. Objectives</h2>\n<p>[Primary and secondary goals of this initiative.]</p>\n<h2>3. Key Findings</h2>\n<p>[Detailed findings supported by data and observations.]</p>\n<h2>4. Action Items & Next Steps</h2>\n<ol>\n  <li>[Immediate action item with owner and target completion date]</li>\n  <li>[Secondary milestone to review during next cycle]</li>\n</ol>`
      },
      {
        id: 'meeting',
        name: 'Meeting Minutes',
        icon: 'fa-users',
        content: `<h1>Executive Meeting Minutes</h1>\n<p><strong>Date:</strong> [Date] | <strong>Time:</strong> [Time] | <strong>Location:</strong> [Room / Virtual]</p>\n<p><strong>Attendees:</strong> [Attendee 1, Attendee 2, Attendee 3]</p>\n<hr>\n<h2>Agenda Topics</h2>\n<ul>\n  <li>Review previous milestone goals</li>\n  <li>Sprint planning & feature alignment</li>\n  <li>Open Q&A discussion</li>\n</ul>\n<h2>Discussion Points</h2>\n<p>[Summary of discussions and key decisions made during the session.]</p>\n<h2>Action Items</h2>\n<table><thead><tr><th>Action Item</th><th>Owner</th><th>Due Date</th><th>Status</th></tr></thead><tbody><tr><td>Deploy updated document editor</td><td>Engineering</td><td>Friday</td><td>In Progress</td></tr><tr><td>Review documentation feedback</td><td>Design Team</td><td>Monday</td><td>Pending</td></tr></tbody></table>`
      },
      {
        id: 'essay',
        name: 'Academic Essay',
        icon: 'fa-pen-nib',
        content: `<h1>[Essay Title]</h1>\n<p><em>[Your Name]<br>[Course Title]<br>[Instructor Name]<br>[Date]</em></p>\n<hr>\n<h2>Introduction</h2>\n<p>[Compelling opening statement introducing the primary subject matter.]</p>\n<p><strong>Thesis:</strong> [Clear, concise statement formulating the central argument.]</p>\n<h2>Main Argument</h2>\n<p>[Thorough examination supported by relevant examples and textual evidence.]</p>\n<h2>Conclusion</h2>\n<p>[Synthesis of primary insights and closing perspectives.]</p>`
      }
    ],
    pdf: [
      {
        id: 'blank',
        name: 'Blank PDF Document',
        icon: 'fa-file-pdf',
        content: '<p><br></p>'
      },
      {
        id: 'invoice',
        name: 'Commercial Invoice',
        icon: 'fa-file-invoice-dollar',
        content: `<h1>COMMERCIAL INVOICE</h1>\n<p><strong>Invoice #:</strong> INV-2026-001 | <strong>Date:</strong> [Date] | <strong>Due Date:</strong> Net 30</p>\n<hr>\n<p><strong>Billed To:</strong> Acme Corporation<br>Attn: Accounts Payable<br>100 Business Parkway, Suite 400</p>\n<table style="width:100%;border-collapse:collapse;margin:18px 0;"><thead><tr style="background:#f1f5f9;"><th style="border:1px solid #cbd5e1;padding:8px 10px;text-align:left;">Service Description</th><th style="border:1px solid #cbd5e1;padding:8px 10px;text-align:right;">Hours / Qty</th><th style="border:1px solid #cbd5e1;padding:8px 10px;text-align:right;">Unit Rate</th><th style="border:1px solid #cbd5e1;padding:8px 10px;text-align:right;">Amount</th></tr></thead><tbody><tr><td style="border:1px solid #cbd5e1;padding:8px 10px;">Software Architecture & Performance Optimization</td><td style="border:1px solid #cbd5e1;padding:8px 10px;text-align:right;">40 hrs</td><td style="border:1px solid #cbd5e1;padding:8px 10px;text-align:right;">$150.00</td><td style="border:1px solid #cbd5e1;padding:8px 10px;text-align:right;">$6,000.00</td></tr><tr><td style="border:1px solid #cbd5e1;padding:8px 10px;">UI/UX System Design Alignment</td><td style="border:1px solid #cbd5e1;padding:8px 10px;text-align:right;">20 hrs</td><td style="border:1px solid #cbd5e1;padding:8px 10px;text-align:right;">$125.00</td><td style="border:1px solid #cbd5e1;padding:8px 10px;text-align:right;">$2,500.00</td></tr><tr><td colspan="3" style="border:1px solid #cbd5e1;padding:8px 10px;text-align:right;"><strong>Total Due:</strong></td><td style="border:1px solid #cbd5e1;padding:8px 10px;text-align:right;"><strong>$8,500.00</strong></td></tr></tbody></table><p style="font-size:12px;color:#64748b;">Payment Methods: Bank Wire, ACH, or Corporate Card. Thank you for your partnership!</p>`
      },
      {
        id: 'certificate',
        name: 'Certificate of Excellence',
        icon: 'fa-award',
        content: `<div style="text-align:center;padding:36px;border:4px double #0284c7;border-radius:12px;background:#f8fafc;"><h1 style="color:#0f172a;letter-spacing:1px;font-size:28px;">CERTIFICATE OF ACHIEVEMENT</h1><p style="font-size:15px;color:#64748b;margin:14px 0 6px;">This certificate is proudly conferred upon</p><h2 style="color:#0284c7;font-size:26px;margin:10px 0 16px;">[Recipient Full Name]</h2><p style="max-width:540px;margin:0 auto;color:#334155;line-height:1.6;">In recognition of outstanding dedication, visionary leadership, and exemplary contributions to document engineering excellence.</p><div style="display:flex;justify-content:space-between;margin-top:40px;padding:0 40px;"><div style="border-top:1px solid #94a3b8;width:160px;padding-top:6px;font-size:12px;color:#64748b;">Authorized Signature</div><div style="border-top:1px solid #94a3b8;width:160px;padding-top:6px;font-size:12px;color:#64748b;">Date Awarded</div></div></div>`
      },
      {
        id: 'memo',
        name: 'Official Policy Memo',
        icon: 'fa-clipboard-list',
        content: `<h1>MEMORANDUM</h1>\n<p><strong>TO:</strong> All Engineering & Operations Teams<br><strong>FROM:</strong> Executive Leadership<br><strong>DATE:</strong> [Date]<br><strong>SUBJECT:</strong> Next-Generation Document Processing Guidelines</p>\n<hr>\n<h2>1. Purpose</h2>\n<p>This memorandum outlines standard procedures and security policies for multi-format document workflows.</p>\n<h2>2. Key Directives</h2>\n<ul><li>Ensure high-fidelity fidelity parsing for DOCX, XLSX, and PPTX formats.</li><li>Enforce responsive layout boundaries across desktop, tablet, and mobile devices.</li></ul>`
      }
    ],
    xlsx: [
      {
        id: 'blank',
        name: 'Blank Spreadsheet',
        icon: 'fa-table-cells',
        content: ''
      },
      {
        id: 'budget',
        name: 'Budget & Expense Tracker',
        icon: 'fa-coins',
        content: 'BUDGET_TEMPLATE'
      },
      {
        id: 'sales',
        name: 'Sales & Revenue Sheet',
        icon: 'fa-chart-line',
        content: 'SALES_TEMPLATE'
      },
      {
        id: 'tasks',
        name: 'Project Task Schedule',
        icon: 'fa-list-check',
        content: 'TASKS_TEMPLATE'
      },
      {
        id: 'inventory',
        name: 'Inventory Log',
        icon: 'fa-boxes-stacked',
        content: 'INVENTORY_TEMPLATE'
      }
    ],
    pptx: [
      {
        id: 'pitch',
        name: 'Executive Pitch Deck',
        icon: 'fa-presentation-screen',
        content: 'PPTX_PITCH'
      },
      {
        id: 'blank',
        name: 'Blank Slide Deck',
        icon: 'fa-file-powerpoint',
        content: 'PPTX_BLANK'
      },
      {
        id: 'showcase',
        name: 'Project Showcase',
        icon: 'fa-photo-film',
        content: 'PPTX_SHOWCASE'
      },
      {
        id: 'comparison',
        name: '2-Column Comparison',
        icon: 'fa-columns',
        content: 'PPTX_COMPARISON'
      }
    ],
    html: [
      {
        id: 'boilerplate',
        name: 'HTML5 Boilerplate',
        icon: 'fa-html5',
        content: 'HTML_BOILERPLATE'
      },
      {
        id: 'landing',
        name: 'Modern Landing Page',
        icon: 'fa-globe',
        content: 'HTML_LANDING'
      },
      {
        id: 'portfolio',
        name: 'Developer Portfolio',
        icon: 'fa-address-card',
        content: 'HTML_PORTFOLIO'
      },
      {
        id: 'blog',
        name: 'Clean Article Post',
        icon: 'fa-newspaper',
        content: 'HTML_BLOG'
      }
    ],
    md: [
      {
        id: 'readme',
        name: 'GitHub Project README',
        icon: 'fa-book-open',
        content: 'MD_README'
      },
      {
        id: 'blank',
        name: 'Blank Markdown',
        icon: 'fab fa-markdown',
        content: 'MD_BLANK'
      },
      {
        id: 'docs',
        name: 'API & Technical Docs',
        icon: 'fa-code-branch',
        content: 'MD_DOCS'
      },
      {
        id: 'sprint',
        name: 'Sprint Release Notes',
        icon: 'fa-rocket',
        content: 'MD_SPRINT'
      },
      {
        id: 'checklist',
        name: 'Task Checklist',
        icon: 'fa-square-check',
        content: 'MD_CHECKLIST'
      }
    ],
    txt: [
      {
        id: 'blank',
        name: 'Blank Plain Text',
        icon: 'fa-file-lines',
        content: ''
      },
      {
        id: 'notes',
        name: 'Meeting Quick Notes',
        icon: 'fa-note-sticky',
        content: `MEETING QUICK NOTES\n===================\nDate: [Date]\nParticipants: [Names]\n\nKey Takeaways:\n- Aligned sprint delivery scope\n- Reviewed multi-format reader updates\n\nNext Actions:\n1. Verify responsive design on mobile and tablet\n2. Run regression checks on Excel and PowerPoint\n`
      },
      {
        id: 'config',
        name: 'App Configuration File',
        icon: 'fa-sliders',
        content: `[app_configuration]\nenvironment = production\nversion = 2.5.0\nmax_document_size_mb = 50\nauto_save_interval_sec = 2.5\ntheme = dark\nenable_hardware_acceleration = true\n`
      }
    ]
  };

  // Backwards compatibility alias
  const TEMPLATES = FORMAT_TEMPLATES.docx;

  // Application State
  window.DocFlow = window.DocFlow || {};
  window.DocFlow.currentMode = 'empty'; // 'empty' | 'edit' | 'view'
  window.DocFlow.isModified = false;

  const emptyState = $('#emptyState');
  const pdfWrap = $('#pdfWrap');
  const editorWrap = $('#editorWrap');
  const ribbonContainer = $('#ribbonContainer');
  const fileNameDisplay = $('#fileNameDisplay');
  const modifiedDot = $('#modifiedDot');
  const fileTypeInfo = $('#fileTypeInfo');
  const modeInfo = $('#modeInfo');

  // ==========================================================================
  // IndexedDB Storage for PDF Documents (Issue 1)
  // ==========================================================================
  const PdfStore = {
    DB_NAME: 'DocFlow_PDF_Store',
    STORE_NAME: 'pdf_files',
    _dbPromise: null,

    getDb() {
      if (!this._dbPromise) {
        this._dbPromise = new Promise((resolve, reject) => {
          const req = indexedDB.open(this.DB_NAME, 1);
          req.onupgradeneeded = e => {
            const db = e.target.result;
            if (!db.objectStoreNames.contains(this.STORE_NAME)) {
              db.createObjectStore(this.STORE_NAME, { keyPath: 'name' });
            }
          };
          req.onsuccess = e => resolve(e.target.result);
          req.onerror = e => reject(e.target.error);
        });
      }
      return this._dbPromise;
    },

    async set(name, arrayBuffer) {
      if (!name || !arrayBuffer) return;
      try {
        const db = await this.getDb();
        return new Promise((resolve, reject) => {
          const tx = db.transaction(this.STORE_NAME, 'readwrite');
          const store = tx.objectStore(this.STORE_NAME);
          store.put({ name: name.toLowerCase(), buffer: arrayBuffer, timestamp: Date.now() });
          tx.oncomplete = () => resolve(true);
          tx.onerror = e => reject(e.target.error);
        });
      } catch (err) {
        console.warn('PdfStore save error:', err);
      }
    },

    async get(name) {
      if (!name) return null;
      try {
        const db = await this.getDb();
        return new Promise((resolve, reject) => {
          const tx = db.transaction(this.STORE_NAME, 'readonly');
          const store = tx.objectStore(this.STORE_NAME);
          const req = store.get(name.toLowerCase());
          req.onsuccess = () => resolve(req.result ? req.result.buffer : null);
          req.onerror = e => reject(e.target.error);
        });
      } catch (err) {
        console.warn('PdfStore get error:', err);
        return null;
      }
    },

    async remove(name) {
      if (!name) return;
      try {
        const db = await this.getDb();
        const tx = db.transaction(this.STORE_NAME, 'readwrite');
        tx.objectStore(this.STORE_NAME).delete(name.toLowerCase());
      } catch (e) { }
    },

    async clear() {
      try {
        const db = await this.getDb();
        const tx = db.transaction(this.STORE_NAME, 'readwrite');
        tx.objectStore(this.STORE_NAME).clear();
      } catch (e) { }
    }
  };

  // ==========================================================================
  // IndexedDB Storage for Layout Settings (Issue 1a)
  // Margin, Size, Page Color, Spacing, Padding, Page Border, Background Image,
  // Slide Color, Slide Theme
  // ==========================================================================
  const LayoutStore = {
    DB_NAME: 'DocFlow_Layout_Store',
    STORE_NAME: 'layout_settings',
    _dbPromise: null,

    getDb() {
      if (!this._dbPromise) {
        this._dbPromise = new Promise((resolve, reject) => {
          const req = indexedDB.open(this.DB_NAME, 1);
          req.onupgradeneeded = e => {
            const db = e.target.result;
            if (!db.objectStoreNames.contains(this.STORE_NAME)) {
              db.createObjectStore(this.STORE_NAME, { keyPath: 'docKey' });
            }
          };
          req.onsuccess = e => resolve(e.target.result);
          req.onerror = e => reject(e.target.error);
        });
      }
      return this._dbPromise;
    },

    async set(docKey, key, val) {
      if (!docKey) return;
      const normKey = docKey.toLowerCase();
      try {
        const db = await this.getDb();
        return new Promise((resolve, reject) => {
          const tx = db.transaction(this.STORE_NAME, 'readwrite');
          const store = tx.objectStore(this.STORE_NAME);
          const getReq = store.get(normKey);
          getReq.onsuccess = () => {
            const record = getReq.result || { docKey: normKey, settings: {} };
            if (!record.settings) record.settings = {};
            record.settings[key] = val;
            record.updatedAt = Date.now();
            store.put(record);
          };
          tx.oncomplete = () => resolve(true);
          tx.onerror = e => reject(e.target.error);
        });
      } catch (err) {
        console.warn('LayoutStore set error:', err);
      }
    },

    async getAll(docKey) {
      if (!docKey) return null;
      const normKey = docKey.toLowerCase();
      try {
        const db = await this.getDb();
        return new Promise((resolve, reject) => {
          const tx = db.transaction(this.STORE_NAME, 'readonly');
          const store = tx.objectStore(this.STORE_NAME);
          const req = store.get(normKey);
          req.onsuccess = () => resolve(req.result ? req.result.settings : null);
          req.onerror = e => reject(e.target.error);
        });
      } catch (err) {
        console.warn('LayoutStore getAll error:', err);
        return null;
      }
    },

    async remove(docKey) {
      if (!docKey) return;
      try {
        const db = await this.getDb();
        const tx = db.transaction(this.STORE_NAME, 'readwrite');
        tx.objectStore(this.STORE_NAME).delete(docKey.toLowerCase());
      } catch (e) { }
    },

    async clear() {
      try {
        const db = await this.getDb();
        const tx = db.transaction(this.STORE_NAME, 'readwrite');
        tx.objectStore(this.STORE_NAME).clear();
      } catch (e) { }
    }
  };

  // ==========================================================================
  // IndexedDB Storage for Protected & Locked Documents (Issue 3)
  // Per-file password & lock state storage that cannot overwrite other files
  // ==========================================================================
  const FileLockStore = {
    DB_NAME: 'DocFlow_Lock_Store',
    STORE_NAME: 'locked_files',
    _dbPromise: null,

    getDb() {
      if (!this._dbPromise) {
        this._dbPromise = new Promise((resolve, reject) => {
          const req = indexedDB.open(this.DB_NAME, 1);
          req.onupgradeneeded = e => {
            const db = e.target.result;
            if (!db.objectStoreNames.contains(this.STORE_NAME)) {
              db.createObjectStore(this.STORE_NAME, { keyPath: 'name' });
            }
          };
          req.onsuccess = e => resolve(e.target.result);
          req.onerror = e => reject(e.target.error);
        });
      }
      return this._dbPromise;
    },

    async lock(name, password) {
      if (!name) return;
      const normName = name.toLowerCase().trim();
      const pin = String(password || '').trim();
      try {
        const db = await this.getDb();
        await new Promise((resolve, reject) => {
          const tx = db.transaction(this.STORE_NAME, 'readwrite');
          const store = tx.objectStore(this.STORE_NAME);
          store.put({
            name: normName,
            password: pin,
            isLocked: true,
            lockedAt: Date.now()
          });
          tx.oncomplete = () => resolve(true);
          tx.onerror = e => reject(e.target.error);
        });
      } catch (err) {
        console.warn('FileLockStore save error:', err);
      }
      try {
        const cache = JSON.parse(localStorage.getItem('docflow_locked_docs') || '{}');
        cache[normName] = { isLocked: true, password: pin };
        localStorage.setItem('docflow_locked_docs', JSON.stringify(cache));
      } catch (_) { }
    },

    async unlock(name) {
      if (!name) return;
      const normName = name.toLowerCase().trim();
      try {
        const db = await this.getDb();
        const tx = db.transaction(this.STORE_NAME, 'readwrite');
        tx.objectStore(this.STORE_NAME).delete(normName);
      } catch (e) { }
      try {
        const cache = JSON.parse(localStorage.getItem('docflow_locked_docs') || '{}');
        delete cache[normName];
        localStorage.setItem('docflow_locked_docs', JSON.stringify(cache));
      } catch (_) { }
    },

    async get(name) {
      if (!name) return null;
      const normName = name.toLowerCase().trim();
      try {
        const db = await this.getDb();
        return new Promise((resolve, reject) => {
          const tx = db.transaction(this.STORE_NAME, 'readonly');
          const store = tx.objectStore(this.STORE_NAME);
          const req = store.get(normName);
          req.onsuccess = () => resolve(req.result || null);
          req.onerror = () => resolve(null);
        });
      } catch (e) {
        try {
          const cache = JSON.parse(localStorage.getItem('docflow_locked_docs') || '{}');
          return cache[normName] || null;
        } catch (_) {
          return null;
        }
      }
    },

    async verifyPassword(name, enteredPassword) {
      if (!name) return false;
      const entry = await this.get(name);
      if (!entry || !entry.isLocked) return true;
      const expected = String(entry.password || '').trim();
      const entered = String(enteredPassword || '').trim();
      return expected === entered;
    },

    isLockedSync(name) {
      if (!name) return false;
      try {
        const cache = JSON.parse(localStorage.getItem('docflow_locked_docs') || '{}');
        const entry = cache[name.toLowerCase().trim()];
        return !!(entry && entry.isLocked);
      } catch (_) {
        return false;
      }
    }
  };

  // Helper to persist layout setting to active tab & IndexedDB
  async function updateLayoutSetting(key, val) {
    const activeTab = window.DocFlow.UI?.Tabs?.get?.(window.DocFlow.UI.Tabs.activeId);
    const docKey = activeTab ? (activeTab.name || activeTab.id) : '__global_layout__';
    if (activeTab) {
      if (!activeTab.layoutSettings) activeTab.layoutSettings = {};
      activeTab.layoutSettings[key] = val;
      window.DocFlow.UI?.Tabs?.save?.();
    }
    await LayoutStore.set(docKey, key, val);
    await LayoutStore.set('__global_layout__', key, val);
  }

  // Helper to apply saved layout settings to the DOM
  const DOCX_PAPER_SIZES_MM = {
    letter: [215.9, 279.4],
    a4: [210, 297],
    legal: [215.9, 355.6],
    executive: [184.15, 266.7],
    a3: [297, 420],
    a5: [148, 210],
    b4: [250, 353],
    b5: [182, 257],
    tabloid: [279.4, 431.8],
    statement: [139.7, 215.9],
    envelope: [110, 220]
  };

  function applyDocxPaperSize(size) {
    if (!document.body.classList.contains('docx-mode') || !window.DocEditor?.setPaperSize || size === 'custom') {
      return false;
    }
    if (size === 'full') {
      window.DocEditor.setPaperSize(210, 297, true);
      return true;
    }
    if (size && typeof size === 'object') {
      const { width = 816, height = 1056 } = size;
      const wMm = Math.max(80, Math.round(width * 25.4 / 96 * 10) / 10);
      const hMm = Math.max(80, Math.round(height * 25.4 / 96 * 10) / 10);
      window.DocEditor.setPaperSize(wMm, hMm, false);
      return true;
    }
    const mm = DOCX_PAPER_SIZES_MM[size];
    if (mm) {
      window.DocEditor.setPaperSize(mm[0], mm[1], false);
      return true;
    }
    return false;
  }

  function applyLayoutSettings(settings) {
    if (!settings) return;
    const page = $('.editor-page');
    const wrap = $('#editorWrap');
    const editor = $('#editor');
    if (!page || !editor) return;

    // 1. Margin
    if (settings.margin) {
      if (typeof settings.margin === 'string') {
        if (typeof applyMarginPreset === 'function') applyMarginPreset(settings.margin, false);
        $$('#marginPopover .margin-opt-item').forEach(el => {
          el.classList.toggle('active', el.dataset.margin === settings.margin);
        });
      } else if (typeof settings.margin === 'object') {
        const { top = 72, bottom = 72, left = 72, right = 72 } = settings.margin;
        const padStr = `${top}px ${right}px ${bottom}px ${left}px`;
        page.style.padding = padStr;
        page.style.setProperty('--editor-page-padding', padStr);
        document.documentElement.style.setProperty('--editor-page-padding', padStr);
        if (document.body.classList.contains('docx-mode') && window.DocEditor?.setMarginsPx) {
          window.DocEditor.setMarginsPx(settings.margin);
        }
      }
    }

    // 2. Size
    if (settings.size) {
      if (typeof settings.size === 'string') {
        if (typeof applyPageSize === 'function') {
          applyPageSize(settings.size, false);
        } else {
          applyDocxPaperSize(settings.size);
        }
        $$('#pageSizePopover .margin-opt-item[data-size]').forEach(el => {
          el.classList.toggle('active', el.dataset.size === settings.size);
        });
      } else if (typeof settings.size === 'object') {
        const { width = 816, height = 1056 } = settings.size;
        applyDocxPaperSize(settings.size);
        page.style.maxWidth = `${width}px`;
        page.style.width = `${width}px`;
        page.style.minHeight = `${height}px`;
      }
    }

    // 3. Page Color
    const wpApp = $('#wordpageApp');
    if (settings.pageColor) {
      const color = settings.pageColor;
      const bgInput = $('#layoutPageBgInput');
      if (bgInput) bgInput.value = color;
      document.documentElement.style.setProperty('--excel-sheet-bg', color);
      page.style.setProperty('background-color', color, 'important');
      page.style.setProperty('--excel-sheet-bg', color);
      page.style.backgroundColor = color;
      if (wrap && wrap.classList.contains('full-size-active')) {
        wrap.style.setProperty('background-color', color, 'important');
      }
      if (wpApp && document.body.classList.contains('docx-mode')) {
        wpApp.style.setProperty('--docx-page-bg', color);
      }
      const excelContainer = document.querySelector('.excel-spreadsheet-container');
      if (excelContainer) {
        excelContainer.style.setProperty('background-color', color, 'important');
        excelContainer.style.setProperty('--excel-sheet-bg', color);
      }
    } else if (wpApp && document.body.classList.contains('docx-mode')) {
      wpApp.style.removeProperty('--docx-page-bg');
    }
    window.DocFlow?.syncPrintPageStyle?.();

    // 4. Spacing (Paragraph Spacing)
    if (settings.spacing) {
      editor.classList.remove('para-spacing-tight', 'para-spacing-relaxed', 'para-spacing-double');
      if (settings.spacing !== 'normal') editor.classList.add(`para-spacing-${settings.spacing}`);
      if (document.body.classList.contains('docx-mode') && window.DocEditor?.setParaSpacing) {
        window.DocEditor.setParaSpacing(settings.spacing);
      }
      $$('#paraSpacingPopover .margin-opt-item').forEach(el => {
        el.classList.toggle('active', el.dataset.spacing === settings.spacing);
      });
    }

    // 5. Padding (Page Canvas Padding — preserve desktop margins consistently on mobile too)
    if (settings.padding) {
      const padMapDesktop = { compact: '36px 36px', normal: '72px 72px', spacious: '96px 96px', edge: '12px 16px' };
      const padStr = padMapDesktop[settings.padding] || settings.padding;
      page.style.padding = padStr;
      page.style.setProperty('--editor-page-padding', padStr);
      document.documentElement.style.setProperty('--editor-page-padding', padStr);
      if (document.body.classList.contains('docx-mode') && window.DocEditor?.setMarginsPx) {
        const pxMap = { compact: { top: 36, bottom: 36, left: 36, right: 36 }, normal: null, spacious: { top: 96, bottom: 96, left: 96, right: 96 }, edge: { top: 12, bottom: 12, left: 16, right: 16 } };
        window.DocEditor.setMarginsPx(pxMap[settings.padding] !== undefined ? pxMap[settings.padding] : null);
      }
      $$('#pagePaddingPopover .margin-opt-item').forEach(el => {
        el.classList.toggle('active', el.dataset.padding === settings.padding);
      });
    }

    // 6. Page Border
    if (settings.pageBorder) {
      page.classList.remove('page-border-box', 'page-border-shadow', 'page-border-double');
      if (settings.pageBorder === 'box') page.classList.add('page-border-box');
      else if (settings.pageBorder === 'shadow') page.classList.add('page-border-shadow');
      else if (settings.pageBorder === 'double') page.classList.add('page-border-double');
      else if (typeof settings.pageBorder === 'object') {
        page.style.border = `${settings.pageBorder.width || '2px'} ${settings.pageBorder.style || 'solid'} ${settings.pageBorder.color || '#3b82f6'}`;
        if (settings.pageBorder.radius) page.style.borderRadius = settings.pageBorder.radius;
      }
      if (document.body.classList.contains('docx-mode') && window.DocEditor?.setPageBorder) {
        window.DocEditor.setPageBorder(settings.pageBorder);
      }
      $$('#pageBorderPopover .margin-opt-item').forEach(el => {
        el.classList.toggle('active', el.dataset.border === settings.pageBorder);
      });
    }

    // 7. Background Image
    if (settings.bgImage) {
      const curSlideCard = document.querySelector('#editor .pptx-slide-wrapper .pptx-slide-card') || document.querySelector('#editor .pptx-slide-card');
      if (curSlideCard) {
        curSlideCard.style.backgroundImage = `url(${settings.bgImage})`;
        curSlideCard.style.backgroundSize = 'cover';
        curSlideCard.style.backgroundPosition = 'center';
        curSlideCard.style.backgroundRepeat = 'no-repeat';
      } else {
        page.style.backgroundImage = `url(${settings.bgImage})`;
        page.style.backgroundSize = 'cover';
        page.style.backgroundPosition = 'center';
        page.style.backgroundRepeat = 'no-repeat';
      }
    }

    // 8. Slide Color
    if (settings.slideColor) {
      const curSlideCard = document.querySelector('#editor .pptx-slide-wrapper .pptx-slide-card') || document.querySelector('#editor .pptx-slide-card');
      if (curSlideCard) {
        curSlideCard.style.backgroundColor = settings.slideColor;
      }
      const pptColorInput = $('#pptBgColorInput');
      if (pptColorInput) pptColorInput.value = settings.slideColor;
    }

    // 9. Slide Theme
    if (settings.slideTheme) {
      const PPT_THEMES_DICT = {
        ocean: { bg: 'linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%)', text: '#f8fafc', border: '1px solid #3b82f6' },
        emerald: { bg: 'linear-gradient(135deg, #064e3b 0%, #047857 100%)', text: '#f0fdf4', border: '1px solid #10b981' },
        sunset: { bg: 'linear-gradient(135deg, #7c2d12 0%, #ea580c 100%)', text: '#fff7ed', border: '1px solid #f97316' },
        royal: { bg: 'linear-gradient(135deg, #3b0764 0%, #7e22ce 100%)', text: '#faf5ff', border: '1px solid #a855f7' },
        obsidian: { bg: 'linear-gradient(135deg, #18181b 0%, #27272a 100%)', text: '#f4f4f5', border: '1px solid #3f3f46' },
        monochrome: { bg: '#ffffff', text: '#0f172a', border: '2px solid #0f172a' }
      };
      const theme = typeof settings.slideTheme === 'string' ? PPT_THEMES_DICT[settings.slideTheme] : settings.slideTheme;
      if (theme) {
        const curSlideCard = document.querySelector('#editor .pptx-slide-wrapper .pptx-slide-card') || document.querySelector('#editor .pptx-slide-card');
        if (curSlideCard) {
          curSlideCard.style.background = theme.bg;
          curSlideCard.style.color = theme.text;
          curSlideCard.style.border = theme.border;
          curSlideCard.querySelectorAll('h1, h2, h3, h4, .slide-title-box, .slide-content-box').forEach(el => el.style.color = theme.text);
        }
      }
    }
  }

  // Load from tab / IndexedDB and apply
  function applyPersistedLayoutSettings(tab) {
    if (tab && tab.layoutSettings) {
      applyLayoutSettings(tab.layoutSettings);
    }
    const docKey = tab ? (tab.name || tab.id) : '__global_layout__';
    const isImportedDoc = !!(tab && (tab.docxSettings?.hasExactMargins || tab.layoutSettings?.preserveImportedLayout));
    LayoutStore.getAll(docKey).then(saved => {
      if (saved && Object.keys(saved).length > 0) {
        if (tab) {
          tab.layoutSettings = Object.assign({}, tab.layoutSettings || {}, saved);
          applyLayoutSettings(tab.layoutSettings);
        } else {
          applyLayoutSettings(saved);
        }
      } else if (!isImportedDoc) {
        LayoutStore.getAll('__global_layout__').then(glob => {
          if (glob && Object.keys(glob).length > 0) {
            if (tab) {
              tab.layoutSettings = Object.assign({}, tab.layoutSettings || {}, glob);
              applyLayoutSettings(tab.layoutSettings);
            } else {
              applyLayoutSettings(glob);
            }
          }
        }).catch(() => { });
      }
    }).catch(err => console.warn('LayoutStore load error:', err));
  }
  window.DocFlow.applyPersistedLayoutSettings = applyPersistedLayoutSettings;

  // Global pending document holder & unlock modal launcher (Issue 1.a)
  let pendingLockedItemToOpen = null;

  function openUnlockDocModal(itemOrTab) {
    if (!itemOrTab) return;
    pendingLockedItemToOpen = itemOrTab;
    const docName = itemOrTab.name || 'Document';
    const pinInput = $('#docUnlockPinInput');
    if (pinInput) pinInput.value = '';
    const desc = $('#docUnlockModal p') || $('#docUnlockModalDesc');
    if (desc) desc.textContent = `Enter password or PIN to unlock "${docName}":`;
    window.DocFlow.UI?.openModal?.('#docUnlockModal');
    setTimeout(() => pinInput?.focus(), 80);
  }
  window.DocFlow.openUnlockDocModal = openUnlockDocModal;

  // ==========================================================================
  // Recent Files Manager (Persistent, Individual Delete, Clear All, Reopen)
  // ==========================================================================
  const Recent = {
    KEY: 'docflow_recent_docs',

    getAll() {
      try {
        const raw = localStorage.getItem(this.KEY);
        return raw ? JSON.parse(raw) : [];
      } catch (e) {
        return [];
      }
    },

    saveAll(list) {
      try {
        localStorage.setItem(this.KEY, JSON.stringify(list.slice(0, 30)));
      } catch (e) {
        console.warn('Recent files storage warning:', e);
      }
    },

    add(doc) {
      if (!doc || !doc.name) return;
      let list = this.getAll();
      // Remove previous entry with same name to prevent duplicates or data conflict
      list = list.filter(item => item.name.toLowerCase() !== doc.name.toLowerCase());

      const ext = (doc.name.split('.').pop() || '').toLowerCase();
      const isPdf = ext === 'pdf' || doc.type === 'PDF';
      let calcSize = doc.size;
      if (!calcSize || calcSize <= 0) {
        if (doc.pdfData) {
          calcSize = doc.pdfData.byteLength || (doc.pdfData.buffer ? doc.pdfData.buffer.byteLength : 0);
        } else if (doc.content) {
          calcSize = new Blob([doc.content]).size;
        } else {
          calcSize = 1024;
        }
      }

      const entry = {
        id: 'rec_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6),
        name: doc.name,
        type: doc.type || (isPdf ? 'PDF' : ext.toUpperCase()) || 'DOC',
        mode: doc.mode || (isPdf ? 'view' : 'edit'),
        content: doc.content || '<p><br></p>',
        size: calcSize,
        docxSettings: doc.docxSettings || null,
        layoutSettings: doc.layoutSettings || null,
        createdAt: doc.createdAt || doc.createdDate || Date.now(),
        timestamp: Date.now()
      };

      if (doc.pdfData) {
        PdfStore.set(doc.name, doc.pdfData);
      }

      list.unshift(entry);
      this.saveAll(list);
      this.render();
      try { this.renderDropdown($('#recentTabsSearchInput')?.value || ''); } catch (_) { }
    },

    updateContent(name, newContent, newSize) {
      if (!name) return;
      const list = this.getAll();
      const item = list.find(d => d.name.toLowerCase() === name.toLowerCase());
      const computedSize = newSize || (newContent ? new Blob([newContent]).size : (item?.size || 1024));
      if (item) {
        item.content = newContent;
        item.size = computedSize;
        item.timestamp = Date.now();
        this.saveAll(list);
        this.render();
        try { this.renderDropdown($('#recentTabsSearchInput')?.value || ''); } catch (_) { }
      } else {
        this.add({
          name: name,
          content: newContent,
          size: computedSize,
          mode: 'edit'
        });
      }
    },

    remove(id) {
      let list = this.getAll();
      const target = list.find(item => item.id === id);
      if (target) {
        const normName = (target.name || '').toLowerCase();
        // Synchronize removal across PdfStore, LayoutStore, FileLockStore, and matching open tabs
        if (target.type === 'PDF' || normName.endsWith('.pdf')) {
          PdfStore.remove(target.name);
        }
        LayoutStore.remove(target.name);
        if (FileLockStore && typeof FileLockStore.unlock === 'function') {
          FileLockStore.unlock(target.name);
        }

        const tabsApi = window.DocFlow?.UI?.Tabs;
        if (tabsApi && Array.isArray(tabsApi.list)) {
          const matchingTabs = tabsApi.list.filter(t => (t.name || '').toLowerCase() === normName);
          matchingTabs.forEach(t => {
            PdfStore.remove('tab-' + t.id);
            PdfStore.remove('content-' + t.id);
            LayoutStore.remove('tab-' + t.id);
            LayoutStore.remove(t.id);
            try { localStorage.removeItem('df-tab-' + t.id); } catch (_) { }
            if (t.type === 'docx' || normName.endsWith('.docx') || normName.endsWith('.doc')) {
              try { localStorage.removeItem('wordEditorDoc'); } catch (_) { }
            }
            if (typeof tabsApi.close === 'function') {
              tabsApi.close(t.id, true);
            }
          });
        }
      }
      list = list.filter(item => item.id !== id && (!target?.name || (item.name || '').toLowerCase() !== target.name.toLowerCase()));
      this.saveAll(list);
      this.render();
      try { this.renderDropdown($('#recentTabsSearchInput')?.value || ''); } catch (_) { }
      showToast('Removed file from home and all internal sections', 'info');
    },

    clear() {
      const all = this.getAll();
      all.forEach(item => {
        if (item?.name) {
          PdfStore.remove(item.name);
          LayoutStore.remove(item.name);
          FileLockStore.unlock?.(item.name);
        }
      });
      PdfStore.clear?.();
      LayoutStore.clear?.();
      try { localStorage.removeItem('wordEditorDoc'); } catch (_) { }
      localStorage.removeItem(this.KEY);
      this.render();
      try { this.renderDropdown($('#recentTabsSearchInput')?.value || ''); } catch (_) { }
    },

    clearAll() {
      const box = $('#clearAllWarningBox');
      if (box) {
        box.style.display = 'flex';
        box.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
      } else {
        window.DocFlow?.UI?.Tabs?.closeAll();
        this.clear();
        showToast('All open files closed and recent documents cleared', 'info');
      }
    },

    openDocument(item) {
      if (!item) return;

      // Check if document is locked (Issue 3)
      const isLocked = item.isLocked || FileLockStore.isLockedSync(item.name);
      if (isLocked) {
        openUnlockDocModal(item);
        return;
      }

      this._proceedOpenDocument(item);
    },

    _proceedOpenDocument(item) {
      // Update timestamp and bring to top of recents when reopened (Issue 1)
      item.timestamp = Date.now();
      let list = this.getAll().filter(d => d.name.toLowerCase() !== item.name.toLowerCase());
      list.unshift(item);
      this.saveAll(list);
      this.render();

      // If document is already open in a tab, switch to it immediately
      const existing = window.DocFlow.UI.Tabs.findByFile ? window.DocFlow.UI.Tabs.findByFile(item.name) : window.DocFlow.UI.Tabs.list.find(t => t.name.toLowerCase() === item.name.toLowerCase());
      if (existing) {
        window.DocFlow.UI.Tabs.switchTo(existing.id);
        showToast(`Switched to "${item.name}"`, 'info');
        return;
      }

      // Reopen PDF documents with full preserved binary data from PdfStore (Issue 1)
      if (item.type === 'PDF' || item.name.toLowerCase().endsWith('.pdf')) {
        showToast(`Loading PDF "${item.name}"...`, 'info');
        PdfStore.get(item.name).then(data => {
          if (data) {
            const tab = window.DocFlow.UI.Tabs.create(item.name, '', 'PDF', 'pdf');
            tab.pdfData = data;
            window.DocFlow.UI.Tabs.activateTab(tab);
            showToast(`Reopened PDF "${item.name}"`, 'success');
          } else {
            showToast(`PDF file data not found in local cache. Please browse to reopen "${item.name}".`, 'info');
            $('#openBtn')?.click();
          }
        }).catch(() => {
          showToast(`To view PDF "${item.name}", please browse or drop the file`, 'info');
          $('#openBtn')?.click();
        });
        return;
      }

      // Reopen with exact saved data without conflict
      const tab = window.DocFlow.UI.Tabs.create(item.name, item.content, item.type || 'DOC', 'edit');
      if (item.docxSettings) tab.docxSettings = Object.assign({}, item.docxSettings);
      if (item.layoutSettings) tab.layoutSettings = Object.assign({}, item.layoutSettings);
      window.DocFlow.UI.Tabs.activateTab(tab);
      if (item.layoutSettings?.pageColor) {
        document.getElementById('wordpageApp')?.style.setProperty('--docx-page-bg', item.layoutSettings.pageColor);
        window.DocFlow?.syncPrintPageStyle?.();
      }
      showToast(`Reopened "${item.name}"`, 'success');
    },

    render() {
      const listEl = $('#recentFilesList');
      if (!listEl) return;

      const list = this.getAll();
      if (!list.length) {
        listEl.innerHTML = `
          <div class="recent-empty-hint">
            <i class="fas fa-clock-rotate-left" style="font-size:22px;margin-bottom:6px;display:block;opacity:0.35;"></i>
            No recent documents yet. Create or open a file to get started.
          </div>
        `;
        return;
      }

      listEl.innerHTML = '';
      list.forEach(item => {
        const card = document.createElement('div');
        card.className = 'recent-file-item';
        card.setAttribute('role', 'button');
        card.setAttribute('tabindex', '0');

        const ext = (item.name.split('.').pop() || '').toLowerCase();
        let iconHtml = '<i class="fas fa-file-lines" style="color:var(--text-muted);"></i>';
        if (ext === 'docx' || ext === 'doc') iconHtml = '<i class="fas fa-file-word" style="color:#2563eb;"></i>';
        else if (ext === 'pdf') iconHtml = '<i class="fas fa-file-pdf" style="color:#dc2626;"></i>';
        else if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') iconHtml = '<i class="fas fa-file-excel" style="color:#16a34a;"></i>';
        else if (ext === 'pptx' || ext === 'ppt') iconHtml = '<i class="fas fa-file-powerpoint" style="color:#ea580c;"></i>';
        else if (ext === 'html' || ext === 'htm') iconHtml = '<i class="fas fa-file-code" style="color:#e34c26;"></i>';
        else if (ext === 'md') iconHtml = '<i class="fab fa-markdown" style="color:#38bdf8;"></i>';

        const isLocked = item.isLocked || FileLockStore.isLockedSync(item.name);
        const lockBadgeHtml = isLocked
          ? `<span class="recent-lock-tag" title="Password Protected Document" style="display:inline-flex;align-items:center;gap:3px;color:#e11d48;font-size:11px;font-weight:700;margin-left:8px;background:rgba(225,29,72,0.1);padding:1px 6px;border-radius:4px;border:1px solid rgba(225,29,72,0.25);"><i class="fas fa-lock"></i> Locked</span>`
          : '';

        const sizeVal = item.size || (item.content ? new Blob([item.content]).size : 1024);
        const sizeStr = formatFileSize(sizeVal);
        const timeStr = formatRelativeTime(item.timestamp);
        const createdTs = item.createdAt || item.timestamp || Date.now();
        const createdStr = formatDateTime(createdTs);

        // Delete button placed in front of each item (front/left)
        card.innerHTML = `
          <button class="recent-item-del-btn" title="Remove from recents" aria-label="Remove ${escHtml(item.name)} from recents">
            <i class="fas fa-trash-alt"></i>
          </button>
          <div class="recent-item-icon" style="position:relative;">
            ${iconHtml}
            ${isLocked ? '<i class="fas fa-lock" style="position:absolute;bottom:-2px;right:-4px;font-size:10px;color:#e11d48;background:var(--bg-primary,#fff);border-radius:50%;padding:1px;" title="Locked"></i>' : ''}
          </div>
          <div class="recent-item-info">
            <div class="recent-item-title" title="${escHtml(item.name)}" style="display:flex;align-items:center;">
              <span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escHtml(item.name)}</span>
              ${lockBadgeHtml}
            </div>
            <div class="recent-item-meta">
              <span>${escHtml(item.type || ext.toUpperCase() || 'DOC')}</span> &bull; 
              <span class="recent-item-size" style="font-weight:600;color:var(--accent);">${sizeStr}</span> &bull; 
              <span title="Last opened / active">${timeStr}</span> &bull; 
              <span class="recent-item-created" title="Creation Date & Time" style="color:var(--text-secondary);"><i class="fas fa-calendar-day" style="font-size:9.5px;color:var(--accent);margin-right:2px;"></i>Created: ${createdStr}</span>
            </div>
          </div>
        `;

        const delBtn = card.querySelector('.recent-item-del-btn');
        delBtn.addEventListener('click', e => {
          e.stopPropagation();
          this.remove(item.id);
        });

        card.addEventListener('click', () => {
          this.openDocument(item);
        });

        card.addEventListener('keydown', e => {
          if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            this.openDocument(item);
          }
        });

        listEl.appendChild(card);
      });
    },
    // Sidebar-style Recent Tabs Dropdown (Requirement 2)
    renderDropdown(filterText = '') {
      const listEl = $('#recentTabsDropdownList');
      const badge = $('#recentTabsCountBadge');
      if (!listEl) return;
      const allDocs = this.getAll();
      if (badge) badge.textContent = allDocs.length;

      let list = allDocs;
      if (filterText && filterText.trim()) {
        const query = filterText.trim().toLowerCase();
        list = list.filter(d => (d.name && d.name.toLowerCase().includes(query)) || (d.type && d.type.toLowerCase().includes(query)));
      }

      listEl.innerHTML = '';
      if (!list.length) {
        listEl.innerHTML = `
          <div class="recent-tab-empty">
            <i class="fas fa-folder-open"></i>
            <div>${filterText ? 'No matching recent files' : 'No recent documents yet'}</div>
          </div>
        `;
        return;
      }

      const activeTabs = window.DocFlow?.UI?.Tabs?.list || [];

      list.forEach(item => {
        const card = document.createElement('div');
        card.className = 'recent-tab-item';
        card.setAttribute('role', 'listitem');
        card.setAttribute('tabindex', '0');

        const ext = (item.name.split('.').pop() || '').toLowerCase();
        let iconHtml = '<i class="fas fa-file-lines" style="color:var(--text-secondary);"></i>';
        if (item.type === 'PDF' || ext === 'pdf') {
          iconHtml = '<i class="fas fa-file-pdf" style="color:#ef4444;"></i>';
        } else if (ext === 'xlsx' || ext === 'xls' || ext === 'csv' || item.type === 'XLSX' || item.type === 'EXCEL' || item.type === 'CSV') {
          iconHtml = '<i class="fas fa-file-excel" style="color:#10b981;"></i>';
        } else if (ext === 'docx' || ext === 'doc' || item.type === 'DOCX') {
          iconHtml = '<i class="fas fa-file-word" style="color:#3b82f6;"></i>';
        } else if (ext === 'pptx' || ext === 'ppt' || item.type === 'PPTX' || item.type === 'powerpoint') {
          iconHtml = '<i class="fas fa-file-powerpoint" style="color:#f97316;"></i>';
        } else if (ext === 'md' || item.type === 'MD') {
          iconHtml = '<i class="fab fa-markdown" style="color:#8b5cf6;"></i>';
        } else if (ext === 'html' || ext === 'htm' || item.type === 'HTML') {
          iconHtml = '<i class="fas fa-file-code" style="color:#06b6d4;"></i>';
        }

        const isOpen = activeTabs.some(t => t.name.toLowerCase() === item.name.toLowerCase());
        const openBadge = isOpen ? '<span class="recent-tab-pill">Open</span>' : '';
        const sizeVal = item.size || (item.content ? new Blob([item.content]).size : 1024);
        const sizeStr = formatFileSize(sizeVal);
        const timeStr = formatRelativeTime(item.timestamp || item.createdAt);
        const isLocked = item.isLocked || FileLockStore.isLockedSync(item.name);
        const lockIcon = isLocked ? '<i class="fas fa-lock" style="color:#e11d48;font-size:11px;margin-left:6px;" title="Password Protected Document"></i>' : '';

        card.innerHTML = `
          <div class="recent-tab-item-icon">${iconHtml}</div>
          <div class="recent-tab-item-info">
            <div class="recent-tab-item-name" title="${escHtml(item.name)}">${escHtml(item.name)}${lockIcon}</div>
            <div class="recent-tab-item-meta">
              <span>${sizeStr}</span>
              <span>&bull;</span>
              <span>${timeStr}</span>
              ${openBadge}
            </div>
          </div>
        `;
        // { not to add inside this /* <button type="button" class="recent-tab-del-btn" title="Remove from recent files" aria-label="Remove ${escHtml(item.name)}"><i class="fas fa-xmark"></i></button> */}
        const delBtn = card.querySelector('.recent-tab-del-btn');
        if (delBtn) {
          delBtn.addEventListener('click', (e) => {
            e.stopPropagation();
            this.remove(item.id);
            this.renderDropdown(filterText);
            this.render();
          });
        }

        card.addEventListener('click', (e) => {
          e.stopPropagation();
          this.openDocument(item);
          const dd = $('#recentTabsDropdown');
          if (dd) dd.style.display = 'none';
          $('#tabRecentBtn')?.classList.remove('active');
        });

        card.addEventListener('keydown', (e) => {
          if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            this.openDocument(item);
            const dd = $('#recentTabsDropdown');
            if (dd) dd.style.display = 'none';
            $('#tabRecentBtn')?.classList.remove('active');
          }
        });

        listEl.appendChild(card);
      });
    }
  };

  function formatFileSize(bytes) {
    if (!bytes || bytes <= 0 || isNaN(bytes)) return '0 B';
    const units = ['B', 'KB', 'MB', 'GB'];
    let i = 0;
    let val = Number(bytes);
    while (val >= 1024 && i < units.length - 1) {
      val /= 1024;
      i++;
    }
    return (i === 0 ? Math.round(val) : val.toFixed(val < 10 ? 1 : 0)) + ' ' + units[i];
  }

  function formatRelativeTime(ts) {
    if (!ts) return 'Recent';
    const diff = Date.now() - ts;
    const mins = Math.floor(diff / 60000);
    if (mins < 1) return 'Just now';
    if (mins < 60) return `${mins}m ago`;
    const hrs = Math.floor(mins / 60);
    if (hrs < 24) return `${hrs}h ago`;
    const days = Math.floor(hrs / 24);
    if (days < 7) return `${days}d ago`;
    return new Date(ts).toLocaleDateString();
  }

  function formatDateTime(ts) {
    if (!ts) return '';
    const d = new Date(ts);
    if (isNaN(d.getTime())) return '';
    return d.toLocaleDateString(undefined, {
      year: 'numeric',
      month: 'short',
      day: 'numeric'
    }) + ' ' + d.toLocaleTimeString(undefined, {
      hour: '2-digit',
      minute: '2-digit'
    });
  }

  // ==========================================================================
  // Auto-Save Management & 5-Second Inactivity Timer
  // ==========================================================================
  let autoSaveEnabled = true;
  try {
    const storedAutoSave = localStorage.getItem('df-autosave');
    if (storedAutoSave !== null) autoSaveEnabled = storedAutoSave === 'true';
  } catch (e) { }

  let autoSaveTimer = null;

  function updateAutoSaveUI() {
    const icon = $('#autoSaveToggleIcon');
    const text = $('#autoSaveStatusText');
    const dot = $('#fileTabDot');

    if (icon) {
      icon.className = autoSaveEnabled ? 'fas fa-toggle-on' : 'fas fa-toggle-off';
      icon.style.color = autoSaveEnabled ? 'var(--success)' : 'var(--text-muted)';
    }
    if (text) {
      text.textContent = `Auto-Save: ${autoSaveEnabled ? 'ON' : 'OFF'}`;
    }
    if (dot) {
      if (!autoSaveEnabled) {
        dot.className = 'file-tab-dot off';
      } else {
        dot.className = `file-tab-dot ${window.DocFlow.isModified ? 'red' : 'green'}`;
      }
    }
  }

  function setFileTabDot(status) {
    const modifiedDot = $('#modifiedDot');
    const dot = $('#fileTabDot') || modifiedDot;
    if (modifiedDot) {
      if (!autoSaveEnabled && status !== 'off') {
        modifiedDot.className = 'modified-dot';
      } else if (status === 'green' || status === 'saved') {
        modifiedDot.className = 'modified-dot saved';
        modifiedDot.title = 'Saved (Auto-saved)';
      } else if (status === 'red' || status === 'unsaved') {
        modifiedDot.className = 'modified-dot unsaved';
        modifiedDot.title = 'Unsaved changes';
      } else {
        modifiedDot.className = 'modified-dot';
      }
    }
    if (dot && dot !== modifiedDot) {
      dot.className = `file-tab-dot ${status}`;
    }
  }

  function performAutoSave() {
    if (window.DocFlow.currentMode !== 'edit') return;
    const activeTab = window.DocFlow.UI.Tabs.get(window.DocFlow.UI.Tabs.activeId);
    if (!activeTab) return;

    window.DocFlow.UI.Tabs.saveCurrent();
    window.DocFlow.UI.Tabs.save();

    if (Recent) {
      if (document.body.classList.contains('docx-mode') && window.DocEditor?.getContentHtml) {
        Recent.updateContent(activeTab.name, window.DocEditor.getContentHtml());
      } else {
        const editor = $('#editor');
        if (editor) Recent.updateContent(activeTab.name, editor.innerHTML);
      }
    }

    setModified(false);
    setFileTabDot('green');
  }

  let snapshotPersistTimer = null;
  function triggerAutoSaveTimer() {
    if (window.DocFlow.currentMode === 'edit') {
      if (snapshotPersistTimer) clearTimeout(snapshotPersistTimer);
      snapshotPersistTimer = setTimeout(() => {
        window.DocFlow?.UI?.Tabs?.saveCurrent?.();
        window.DocFlow?.UI?.Tabs?.save?.();
      }, 300);
    }

    if (!autoSaveEnabled) return;
    if (window.DocFlow.currentMode !== 'edit') return;

    // Turn dot red immediately upon user activity or typing
    setFileTabDot('red');

    if (autoSaveTimer) clearTimeout(autoSaveTimer);
    autoSaveTimer = setTimeout(() => {
      performAutoSave();
    }, 5000);
  }

  // ==========================================================================
  // Mode Switching & State Coordinator
  // ==========================================================================
  function isExcelOrPptDocument() {
    const activeTab = window.DocFlow?.UI?.Tabs?.get?.(window.DocFlow.UI.Tabs.activeId);
    const name = (activeTab?.name || $('#fileNameDisplay')?.textContent || '').toLowerCase();
    const type = (activeTab?.type || activeTab?.fileType || '').toLowerCase();
    const isExcel = name.endsWith('.xlsx') || name.endsWith('.xls') || name.endsWith('.csv') || type === 'excel' || type === 'csv' || !!document.querySelector('#editor .excel-spreadsheet-container') || !!document.querySelector('#editor .excel-grid-table');
    const isPpt = name.endsWith('.pptx') || name.endsWith('.ppt') || type === 'powerpoint' || !!document.querySelector('#editor .pptx-slide-card') || !!document.querySelector('#editor .pptx-slide-wrapper');
    return !!(isExcel || isPpt);
  }

  function switchMode(mode) {
    window.DocFlow.currentMode = mode;
    document.body.dataset.mode = mode;

    if (emptyState) {
      emptyState.classList.toggle('hidden', mode !== 'empty');
      if (mode === 'empty') Recent.render();
    }
    if (pdfWrap) pdfWrap.classList.toggle('visible', mode === 'view');
    if (editorWrap) editorWrap.classList.toggle('visible', mode === 'edit');
    if (ribbonContainer) ribbonContainer.classList.toggle('visible', mode === 'edit');

    const wordCountItem = $('#wordCountItem');
    const charCountItem = $('#charCountItem');
    const lineInfoWrap = $('#lineInfoWrap');
    const modifiedDot = $('#modifiedDot');

    if (mode === 'view') {
      document.body.classList.remove('slide-deck-mode', 'docx-mode', 'is-excel-or-ppt-file');
      const pptSidebar = $('#pptxSlideSidebar');
      if (pptSidebar) pptSidebar.style.display = 'none';
      $('#editorWrap')?.classList.remove('is-excel-mode');
      $('#editor')?.classList.remove('excel-view-mode', 'is-pptx-deck');
    }

    if (mode === 'empty') {
      if (document.activeElement && (document.activeElement.isContentEditable || document.activeElement.closest?.('#editor, #wordpageApp, [contenteditable="true"]'))) {
        try { document.activeElement.blur(); } catch (_) { }
      }
      $('#saveDropdown')?.classList.remove('show');
      $('#ribbonSaveDropdown')?.classList.remove('show');
      window.DocFlow.UI?.closeAllPopovers?.();
      document.body.classList.remove('reading-mode', 'doc-zoomed');
      if (currentZoom !== 100 && typeof setEditorZoom === 'function') {
        setEditorZoom(100, { quiet: true });
      }
      $('#tabBar')?.classList.remove('visible');
      document.body.classList.remove('slide-deck-mode', 'docx-mode');
      const pptSidebar = $('#pptxSlideSidebar');
      if (pptSidebar) pptSidebar.style.display = 'none';

      $('#editorWrap')?.classList.remove('is-excel-mode');
      const edWrap = document.getElementById('editorWrap');
      if (edWrap) edWrap.style.display = '';
      const ed = $('#editor');
      if (ed) {
        ed.classList.remove('excel-view-mode', 'is-pptx-deck');
        ed.innerHTML = '';
        ed.contentEditable = 'true';
      }
      if (wordCountItem) wordCountItem.style.display = 'none';
      if (charCountItem) charCountItem.style.display = 'none';
      if (lineInfoWrap) lineInfoWrap.style.display = 'none';
      if (modifiedDot) modifiedDot.style.display = 'none';
      if (fileNameDisplay) fileNameDisplay.textContent = 'DocFlow';
      if (fileTypeInfo) fileTypeInfo.textContent = 'No file';
      if (modeInfo) modeInfo.textContent = 'Ready';
    } else {
      const isExcelOrPpt = isExcelOrPptDocument();
      if (isExcelOrPpt) {
        document.body.classList.add('is-excel-or-ppt-file');
        if (wordCountItem) wordCountItem.style.display = 'none';
        if (charCountItem) charCountItem.style.display = 'none';
        if (lineInfoWrap) lineInfoWrap.style.display = 'none';
      } else {
        document.body.classList.remove('is-excel-or-ppt-file');
        if (wordCountItem) wordCountItem.style.display = 'inline-flex';
        if (charCountItem) charCountItem.style.display = 'inline-flex';
        if (lineInfoWrap) lineInfoWrap.style.display = 'inline-flex';
      }
      if (modifiedDot) modifiedDot.style.display = 'inline-block';
      if (modeInfo) modeInfo.textContent = mode === 'edit' ? 'Editing' : 'Viewing';
      if (window.DocFlow.UI?.Tabs?.list?.length > 0) {
        $('#tabBar')?.classList.add('visible');
      }
    }

    if (window.DocFlow.Find) {
      window.DocFlow.Find.closeOutline();
      window.DocFlow.Find.closeFindBar();
    }

    updateBtnStates();
    if (mode === 'edit') {
      window.DocFlow.Editor?.updateCounts();
      window.DocFlow.Editor?.updateCursorPos();
      const editor = $('#editor');
      if (editor) {
        editor.contentEditable = 'true';
      }
      updatePptSidebar();
    } else {
      const sidebar = $('#pptxSlideSidebar');
      if (sidebar) sidebar.style.display = 'none';
    }
  }

  function updateBtnStates() {
    const isEdit = window.DocFlow.currentMode === 'edit';
    const isView = window.DocFlow.currentMode === 'view';
    const outlineBtn = $('#outlineBtn');
    const findBtn = $('#findBtn');

    if (outlineBtn) outlineBtn.style.opacity = isEdit ? '1' : '0.4';
    if (findBtn) findBtn.style.opacity = (isEdit || isView) ? '1' : '0.4';

    $$('[data-save]').forEach(b => {
      b.disabled = (b.dataset.save !== 'merge') && !isEdit;
    });
  }

  function updateTopbar(tab) {
    if (!tab) return;
    if (fileNameDisplay) fileNameDisplay.textContent = tab.name;
    if (fileTypeInfo) fileTypeInfo.textContent = tab.fileType || 'No file';
    setModified(tab.modified || false);

    const isExcelOrPpt = isExcelOrPptDocument();
    document.body.classList.toggle('is-excel-or-ppt-file', isExcelOrPpt);
    const wordCountItem = $('#wordCountItem');
    const charCountItem = $('#charCountItem');
    const lineInfoWrap = $('#lineInfoWrap');
    if (isExcelOrPpt) {
      if (wordCountItem) wordCountItem.style.display = 'none';
      if (charCountItem) charCountItem.style.display = 'none';
      if (lineInfoWrap) lineInfoWrap.style.display = 'none';
    } else if (window.DocFlow.currentMode !== 'empty') {
      if (wordCountItem) wordCountItem.style.display = 'inline-flex';
      if (charCountItem) charCountItem.style.display = 'inline-flex';
      if (lineInfoWrap) lineInfoWrap.style.display = 'inline-flex';
    }
  }

  function setModified(modified) {
    window.DocFlow.isModified = !!modified;
    const tab = window.DocFlow.UI.Tabs.get(window.DocFlow.UI.Tabs.activeId);
    if (tab) tab.modified = !!modified;

    if (modifiedDot) modifiedDot.classList.toggle('show', !!modified);

    // Synchronize tab save dot in #tabList (Bug 4: Green when saved, Red when modified)
    const activeTabEl = document.querySelector('.tab.active');
    if (activeTabEl) {
      activeTabEl.classList.toggle('modified', !!modified);
      const dot = activeTabEl.querySelector('.tab-save-dot');
      if (dot) {
        dot.className = `tab-save-dot ${modified ? 'unsaved' : 'saved'}`;
        dot.title = modified ? 'Unsaved changes (Red)' : 'Saved (Green)';
      }
    }

    if (modified && autoSaveEnabled) {
      setFileTabDot('red');
    } else if (!modified && autoSaveEnabled) {
      setFileTabDot('green');
    }
  }

  function handleTabSave(tabId) {
    const tab = window.DocFlow.UI.Tabs.get(tabId || window.DocFlow.UI.Tabs.activeId);
    if (!tab) return;
    if (window.DocFlow.UI.Tabs.activeId !== tab.id) {
      window.DocFlow.UI.Tabs.switchTo(tab.id);
    }
    const ext = (tab.name.split('.').pop() || 'html').toLowerCase();
    if (ext === 'docx') {
      window.DocFlow.FileIO?.saveAsDocx();
    } else if (ext === 'xlsx' || ext === 'xls') {
      window.DocFlow.FileIO?.saveAsXlsx();
    } else if (ext === 'pptx' || ext === 'ppt') {
      window.DocFlow.FileIO?.saveAsPptx();
    } else if (ext === 'txt') {
      window.DocFlow.FileIO?.saveAsTxt();
    } else if (ext === 'md' || ext === 'markdown') {
      window.DocFlow.FileIO?.saveAsMarkdown();
    } else if (ext === 'pdf') {
      window.DocFlow.FileIO?.exportAsPdf();
    } else {
      window.DocFlow.FileIO?.saveAsHtml();
    }
    setModified(false);
  }

  // ==========================================================================
  // New Document Modal & Format Selector (.docx, .pdf, .xlsx, .pptx, .html, .txt, .md)
  // ==========================================================================
  // ==========================================================================
  // New Document Modal & Format Selector (.docx, .pdf, .xlsx, .pptx, .html, .txt, .md)
  // Issue 6: Auto-changes templates dynamically according to file extension
  // ==========================================================================
  let selectedFormat = 'docx';
  let selectedTemplateId = 'blank';

  function initNewDocModal() {
    const titleInput = $('#newDocTitleInput');
    const formatPills = $$('#formatPillGroup .format-pill');
    const grid = $('#templateGrid');
    const createBtn = $('#newDocCreateBtn');

    function renderTemplatesForFormat(ext) {
      if (!grid) return;
      const list = FORMAT_TEMPLATES[ext] || FORMAT_TEMPLATES.docx;
      grid.innerHTML = '';

      // Reset template selection if not in new list
      if (!list.some(t => t.id === selectedTemplateId)) {
        selectedTemplateId = list[0].id;
      }

      list.forEach(tmpl => {
        const card = document.createElement('div');
        const isSelected = tmpl.id === selectedTemplateId;
        card.className = `template-card ${isSelected ? 'active selected' : ''}`;
        card.setAttribute('role', 'button');
        card.setAttribute('tabindex', '0');
        card.dataset.id = tmpl.id;
        card.title = tmpl.name;
        card.innerHTML = `<i class="fas ${tmpl.icon}"></i><span title="${tmpl.name}">${tmpl.name}</span>`;

        card.addEventListener('click', () => {
          grid.querySelectorAll('.template-card').forEach(c => {
            c.classList.remove('active', 'selected');
          });
          card.classList.add('active', 'selected');
          selectedTemplateId = tmpl.id;
        });

        card.addEventListener('dblclick', () => {
          selectedTemplateId = tmpl.id;
          handleCreateDocument();
        });

        card.addEventListener('keydown', e => {
          if (e.key === 'Enter') {
            e.preventDefault();
            selectedTemplateId = tmpl.id;
            handleCreateDocument();
          }
        });

        grid.appendChild(card);
      });
    }

    // Switch format via pills
    formatPills.forEach(pill => {
      pill.addEventListener('click', () => {
        formatPills.forEach(p => p.classList.remove('active'));
        pill.classList.add('active');
        selectedFormat = pill.dataset.ext || 'docx';
        renderTemplatesForFormat(selectedFormat);
      });
    });

    // Auto-detect extension typed in document title input (Issue 6)
    titleInput?.addEventListener('input', () => {
      const val = titleInput.value.trim().toLowerCase();
      const match = val.match(/\.(docx|pdf|xlsx|xls|pptx|ppt|html|htm|txt|md|markdown)$/i);
      if (match) {
        let ext = match[1].toLowerCase();
        if (ext === 'xls') ext = 'xlsx';
        if (ext === 'ppt') ext = 'pptx';
        if (ext === 'htm') ext = 'html';
        if (ext === 'markdown') ext = 'md';
        if (ext !== selectedFormat && FORMAT_TEMPLATES[ext]) {
          selectedFormat = ext;
          formatPills.forEach(p => {
            p.classList.toggle('active', p.dataset.ext === ext);
          });
          renderTemplatesForFormat(ext);
        }
      }
    });

    // Initial render
    renderTemplatesForFormat(selectedFormat);

    // Create button handler
    createBtn?.addEventListener('click', handleCreateDocument);

    function handleCreateDocument() {
      const rawTitle = titleInput ? titleInput.value.trim() : '';
      const docTitle = rawTitle.replace(/\.[^.]+$/, '') || 'Untitled';
      const ext = selectedFormat || 'docx';
      const list = FORMAT_TEMPLATES[ext] || FORMAT_TEMPLATES.docx;
      const tmpl = list.find(t => t.id === selectedTemplateId) || list[0];

      let content = tmpl.content;

      // Handle XLSX templates
      if (ext === 'xlsx') {
        if (tmpl.id === 'blank' || !content) {
          content = window.DocFlow.FileIO?.createBlankExcelGrid(50, 50) || '<p>Spreadsheet Document</p>';
        } else if (tmpl.id === 'budget') {
          content = `<div class="excel-spreadsheet-container"><table class="excel-grid-table"><thead><tr><th class="excel-corner"></th><th class="excel-col-hdr">A</th><th class="excel-col-hdr">B</th><th class="excel-col-hdr">C</th><th class="excel-col-hdr">D</th><th class="excel-col-hdr">E</th></tr></thead><tbody><tr><th class="excel-row-hdr">1</th><td><strong>Category</strong></td><td><strong>Budget</strong></td><td><strong>Actual</strong></td><td><strong>Difference</strong></td><td><strong>Status</strong></td></tr><tr><th class="excel-row-hdr">2</th><td>Software & Cloud</td><td>$12,000</td><td>$10,500</td><td>+$1,500</td><td>Under Budget</td></tr><tr><th class="excel-row-hdr">3</th><td>Office & Operations</td><td>$5,000</td><td>$4,800</td><td>+$200</td><td>Under Budget</td></tr><tr><th class="excel-row-hdr">4</th><td>Marketing & Growth</td><td>$8,000</td><td>$8,400</td><td>-$400</td><td>Review</td></tr><tr><th class="excel-row-hdr">5</th><td><strong>Total Spend</strong></td><td><strong>$25,000</strong></td><td><strong>$23,700</strong></td><td><strong>+$1,300</strong></td><td><strong>On Target</strong></td></tr></tbody></table></div>`;
        } else if (tmpl.id === 'sales') {
          content = `<div class="excel-spreadsheet-container"><table class="excel-grid-table"><thead><tr><th class="excel-corner"></th><th class="excel-col-hdr">A</th><th class="excel-col-hdr">B</th><th class="excel-col-hdr">C</th><th class="excel-col-hdr">D</th><th class="excel-col-hdr">E</th></tr></thead><tbody><tr><th class="excel-row-hdr">1</th><td><strong>Product Line</strong></td><td><strong>Quarter</strong></td><td><strong>Units Sold</strong></td><td><strong>Revenue</strong></td><td><strong>Margin %</strong></td></tr><tr><th class="excel-row-hdr">2</th><td>Enterprise Suite</td><td>Q1 2026</td><td>450</td><td>$45,000</td><td>78%</td></tr><tr><th class="excel-row-hdr">3</th><td>Team Pro License</td><td>Q1 2026</td><td>1,200</td><td>$36,000</td><td>65%</td></tr><tr><th class="excel-row-hdr">4</th><td>Developer Cloud</td><td>Q1 2026</td><td>820</td><td>$28,700</td><td>72%</td></tr><tr><th class="excel-row-hdr">5</th><td><strong>Grand Total</strong></td><td><strong>Q1 2026</strong></td><td><strong>2,470</strong></td><td><strong>$109,700</strong></td><td><strong>71.5%</strong></td></tr></tbody></table></div>`;
        } else if (tmpl.id === 'tasks') {
          content = `<div class="excel-spreadsheet-container"><table class="excel-grid-table"><thead><tr><th class="excel-corner"></th><th class="excel-col-hdr">A</th><th class="excel-col-hdr">B</th><th class="excel-col-hdr">C</th><th class="excel-col-hdr">D</th><th class="excel-col-hdr">E</th></tr></thead><tbody><tr><th class="excel-row-hdr">1</th><td><strong>Task ID</strong></td><td><strong>Task Title</strong></td><td><strong>Owner</strong></td><td><strong>Priority</strong></td><td><strong>Status</strong></td></tr><tr><th class="excel-row-hdr">2</th><td>TSK-101</td><td>Responsive Layout Validation</td><td>Alex</td><td>High</td><td>In Progress</td></tr><tr><th class="excel-row-hdr">3</th><td>TSK-102</td><td>PowerPoint Overflow Protection</td><td>Sarah</td><td>Critical</td><td>Completed</td></tr><tr><th class="excel-row-hdr">4</th><td>TSK-103</td><td>Markdown Preview Engine Fix</td><td>David</td><td>High</td><td>Completed</td></tr><tr><th class="excel-row-hdr">5</th><td>TSK-104</td><td>Cross-Device Browser Test</td><td>Team</td><td>Medium</td><td>Pending</td></tr></tbody></table></div>`;
        } else {
          content = `<div class="excel-spreadsheet-container"><table class="excel-grid-table"><thead><tr><th class="excel-corner"></th><th class="excel-col-hdr">A</th><th class="excel-col-hdr">B</th><th class="excel-col-hdr">C</th><th class="excel-col-hdr">D</th></tr></thead><tbody><tr><th class="excel-row-hdr">1</th><td><strong>SKU</strong></td><td><strong>Item Name</strong></td><td><strong>Stock</strong></td><td><strong>Status</strong></td></tr><tr><th class="excel-row-hdr">2</th><td>PRD-001</td><td>Wireless Mouse Pro</td><td>142</td><td>In Stock</td></tr><tr><th class="excel-row-hdr">3</th><td>PRD-002</td><td>Mechanical Keyboard</td><td>58</td><td>Low Stock</td></tr><tr><th class="excel-row-hdr">4</th><td>PRD-003</td><td>4K Ultra Display</td><td>24</td><td>In Stock</td></tr></tbody></table></div>`;
        }
      }
      // Handle PPTX templates
      else if (ext === 'pptx') {
        if (tmpl.id === 'blank' || tmpl.content === 'PPTX_BLANK') {
          content = window.DocFlow.FileIO?.createBlankPresentation() || '<p>Presentation Document</p>';
        } else if (tmpl.id === 'pitch' || tmpl.content === 'PPTX_PITCH') {
          content = `
          <div class="pptx-slide-wrapper" data-transition="fade" style="position:relative;margin:28px auto;max-width:850px;">
            <div class="pptx-slide-card" contenteditable="true" data-slide="1" style="aspect-ratio:16/9;width:100%;max-width:850px;min-height:520px;height:auto;max-height:none;overflow:visible;background:linear-gradient(135deg,#0f172a,#1e293b);color:#f8fafc;border:1px solid #334155;border-radius:12px;padding:48px 40px;box-shadow:var(--shadow-md);display:flex;flex-direction:column;justify-content:center;align-items:center;text-align:center;box-sizing:border-box;">
              <h1 class="pptx-slide-title" style="font-size:36px;font-weight:800;color:#38bdf8;margin:0 0 16px;">Next-Generation Document Platform</h1>
              <p class="pptx-slide-body" style="font-size:18px;color:#94a3b8;max-width:620px;margin:0 0 24px;">Transforming document productivity with high-fidelity reading, native editing, and cross-device workflows.</p>
              <div style="font-size:14px;color:#cbd5e1;font-weight:600;">Presenter: Executive Team &bull; Q4 Strategic Review</div>
            </div>
          </div>
          <div class="pptx-slide-wrapper" data-transition="slide" style="position:relative;margin:28px auto;max-width:850px;">
            <div class="pptx-slide-card" contenteditable="true" data-slide="2" style="aspect-ratio:16/9;width:100%;max-width:850px;min-height:520px;height:auto;max-height:none;overflow:visible;background:var(--bg-secondary);color:var(--text-primary);border:1px solid var(--border);border-radius:12px;padding:36px;box-shadow:var(--shadow-md);display:flex;flex-direction:column;box-sizing:border-box;">
              <h2 class="pptx-slide-title" style="font-size:26px;font-weight:700;color:var(--text-primary);margin:0 0 14px;">The Challenge & Core Innovation</h2>
              <div style="display:grid;grid-template-columns:1fr 1fr;gap:20px;flex:1;">
                <div class="slide-nested-card" style="border:1px solid var(--border);border-radius:8px;padding:18px;background:var(--bg-tertiary);">
                  <h4 style="color:#ef4444;margin:0 0 8px;"><i class="fas fa-triangle-exclamation"></i> Fragmented Formats</h4>
                  <p style="font-size:14px;color:var(--text-secondary);margin:0;">Disparate apps required for Word, Excel, PowerPoint, Markdown, and PDFs lead to workflow friction.</p>
                </div>
                <div class="slide-nested-card" style="border:1px solid var(--border);border-radius:8px;padding:18px;background:var(--bg-tertiary);">
                  <h4 style="color:#16a34a;margin:0 0 8px;"><i class="fas fa-check-circle"></i> Unified Studio</h4>
                  <p style="font-size:14px;color:var(--text-secondary);margin:0;">DocFlow consolidates all modern document formats into a lightning-fast, zero-install workspace.</p>
                </div>
              </div>
            </div>
          </div>`;
        } else if (tmpl.id === 'showcase' || tmpl.content === 'PPTX_SHOWCASE') {
          content = `
          <div class="pptx-slide-wrapper" data-transition="zoom" style="position:relative;margin:28px auto;max-width:850px;">
            <div class="pptx-slide-card" contenteditable="true" data-slide="1" style="aspect-ratio:16/9;width:100%;max-width:850px;min-height:520px;height:auto;max-height:none;overflow:visible;background:var(--bg-secondary);color:var(--text-primary);border:1px solid var(--border);border-radius:12px;padding:36px;box-shadow:var(--shadow-md);display:flex;flex-direction:column;box-sizing:border-box;">
              <h2 class="pptx-slide-title" style="font-size:26px;font-weight:700;color:var(--text-primary);margin:0 0 12px;">Strategic Architecture Showcase</h2>
              <p style="color:var(--text-secondary);margin:0 0 20px;font-size:14px;">Core capabilities designed for enterprise-scale reliability.</p>
              <div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:14px;flex:1;">
                <div class="slide-nested-card" style="border:1px solid var(--border);border-radius:8px;padding:14px;background:var(--bg-tertiary);"><h4 style="color:#0284c7;margin:0 0 6px;">Multi-Format</h4><p style="font-size:13px;color:var(--text-secondary);margin:0;">DOCX, XLSX, PPTX, PDF, HTML, MD support.</p></div>
                <div class="slide-nested-card" style="border:1px solid var(--border);border-radius:8px;padding:14px;background:var(--bg-tertiary);"><h4 style="color:#8b5cf6;margin:0 0 6px;">Zero Overflow</h4><p style="font-size:13px;color:var(--text-secondary);margin:0;">Strict slide boundary containment with Auto-Fit.</p></div>
                <div class="slide-nested-card" style="border:1px solid var(--border);border-radius:8px;padding:14px;background:var(--bg-tertiary);"><h4 style="color:#10b981;margin:0 0 6px;">Responsive</h4><p style="font-size:13px;color:var(--text-secondary);margin:0;">Flawless presentation on desktop, tablet, and mobile.</p></div>
              </div>
            </div>
          </div>`;
        } else {
          content = window.DocFlow.FileIO?.createBlankPresentation() || '<p>Presentation Document</p>';
        }
      }
      // Handle HTML templates
      else if (ext === 'html') {
        let code = '';
        if (tmpl.id === 'landing') {
          code = `<!DOCTYPE html>\n<html lang="en">\n<head>\n  <meta charset="UTF-8">\n  <meta name="viewport" content="width=device-width, initial-scale=1.0">\n  <title>${escHtml(docTitle)} — Launch</title>\n  <style>\n    body { font-family: system-ui, sans-serif; margin: 0; padding: 32px 24px; color: #1e293b; background: #f8fafc; }\n    .hero { max-width: 800px; margin: 0 auto; text-align: center; padding: 40px 20px; }\n    h1 { font-size: 36px; color: #0284c7; margin-bottom: 12px; }\n    p { font-size: 16px; color: #64748b; line-height: 1.6; }\n    .cta-btn { background: #0284c7; color: #fff; border: none; padding: 12px 24px; border-radius: 8px; font-weight: 600; cursor: pointer; font-size: 15px; margin-top: 16px; }\n    .cta-btn:hover { background: #0369a1; }\n    .features { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 20px; max-width: 800px; margin: 40px auto; }\n    .card { background: #fff; border: 1px solid #e2e8f0; border-radius: 8px; padding: 20px; box-shadow: 0 1px 3px rgba(0,0,0,0.05); }\n    .card h3 { margin-top: 0; color: #0f172a; }\n  </style>\n</head>\n<body>\n  <div class="hero">\n    <h1>${escHtml(docTitle)}</h1>\n    <p>Build, preview, and deploy lightning-fast web experiences in real time.</p>\n    <button class="cta-btn" onclick="alert('Welcome!')">Get Started</button>\n  </div>\n  <div class="features">\n    <div class="card"><h3>Feature One</h3><p>Optimized for ultra-responsive performance across all screen sizes.</p></div>\n    <div class="card"><h3>Feature Two</h3><p>Clean single-file architecture with zero external dependencies required.</p></div>\n    <div class="card"><h3>Feature Three</h3><p>Instant live preview with isolated execution sandbox.</p></div>\n  </div>\n</body>\n</html>`;
        } else if (tmpl.id === 'portfolio') {
          code = `<!DOCTYPE html>\n<html lang="en">\n<head>\n  <meta charset="UTF-8">\n  <meta name="viewport" content="width=device-width, initial-scale=1.0">\n  <title>${escHtml(docTitle)} — Portfolio</title>\n  <style>\n    body { font-family: system-ui, sans-serif; max-width: 720px; margin: 0 auto; padding: 40px 20px; color: #1e293b; background: #fff; line-height: 1.6; }\n    h1 { color: #0284c7; margin-bottom: 4px; }\n    .sub { color: #64748b; font-size: 15px; margin-bottom: 24px; }\n    .project { border-left: 3px solid #0284c7; padding-left: 16px; margin: 18px 0; }\n    .tag { display: inline-block; background: #e0f2fe; color: #0369a1; padding: 3px 8px; border-radius: 12px; font-size: 12px; font-weight: 600; margin-right: 6px; }\n  </style>\n</head>\n<body>\n  <h1>${escHtml(docTitle)}</h1>\n  <div class="sub">Senior Software Engineer &bull; Architecture &bull; UI/UX Systems</div>\n  <h2>Selected Projects</h2>\n  <div class="project">\n    <h3>Document Intelligence Engine</h3>\n    <p>Engineered multi-format reading platform with zero-latency preview and full formatting fidelity.</p>\n    <span class="tag">JavaScript</span><span class="tag">HTML5</span><span class="tag">CSS3</span>\n  </div>\n</body>\n</html>`;
        } else if (tmpl.id === 'blog') {
          code = `<!DOCTYPE html>\n<html lang="en">\n<head>\n  <meta charset="UTF-8">\n  <meta name="viewport" content="width=device-width, initial-scale=1.0">\n  <title>${escHtml(docTitle)}</title>\n  <style>\n    body { font-family: Georgia, serif; max-width: 680px; margin: 0 auto; padding: 40px 20px; color: #292524; line-height: 1.8; }\n    h1 { font-family: system-ui, sans-serif; font-size: 32px; color: #0f172a; margin-bottom: 8px; }\n    .meta { color: #78716c; font-size: 13px; font-style: italic; margin-bottom: 28px; }\n    blockquote { border-left: 4px solid #ea580c; padding-left: 16px; margin: 24px 0; color: #57534e; font-style: italic; }\n  </style>\n</head>\n<body>\n  <h1>${escHtml(docTitle)}</h1>\n  <div class="meta">Published on [Date] &bull; 4 min read &bull; Technology & Architecture</div>\n  <p>The evolution of modern web applications has fundamentally reshaped how documents are crafted, shared, and rendered in high-density environments.</p>\n  <blockquote>"Simplicity is prerequisite for reliability." &mdash; Edsger Dijkstra</blockquote>\n  <p>By leveraging native browser primitives and sandboxed runtime viewports, applications can deliver desktop-class experiences directly inside the web browser.</p>\n</body>\n</html>`;
        } else {
          code = `<!DOCTYPE html>\n<html lang="en">\n<head>\n  <meta charset="UTF-8">\n  <meta name="viewport" content="width=device-width, initial-scale=1.0">\n  <title>${escHtml(docTitle)}</title>\n  <style>\n    body { font-family: system-ui, sans-serif; padding: 24px; color: #1e293b; background: #ffffff; line-height: 1.6; }\n    h1 { color: #0284c7; }\n  </style>\n</head>\n<body>\n  <h1>${escHtml(docTitle)}</h1>\n  <p>Start writing your single-file HTML, CSS, and JS application here...</p>\n</body>\n</html>`;
        }
        content = `<pre class="html-code-view" style="font-family:'Fira Code',Consolas,monospace;font-size:13.5px;line-height:1.6;white-space:pre-wrap;word-break:break-all;margin:0;background:transparent;border:none;padding:0;">${escHtml(code)}</pre>`;
      }
      // Handle MD templates
      else if (ext === 'md') {
        let mdCode = '';
        if (tmpl.id === 'readme') {
          mdCode = `# ${docTitle}\n\n> Comprehensive, modern document reader and editor.\n\n## Features\n\n- **Multi-Format Reader**: DOCX, PDF, XLSX, PPTX, HTML, TXT, MD.\n- **Slide Boundary Containment**: Prevents PowerPoint overflow.\n- **Excel Grid Operations**: Full row/column selection and math formulas.\n- **Responsive Interface**: Flawless experience on all devices.\n\n## Quick Start\n\n\`\`\`bash\n# Open index.html directly in any modern browser\n\`\`\`\n\n## License\n\nMIT License &copy; 2026 DocFlow Team.`;
        } else if (tmpl.id === 'docs') {
          mdCode = `# ${docTitle} — API Documentation\n\n## Overview\n\nThis API provides complete document conversion and parsing facilities.\n\n### Endpoints\n\n| Method | Endpoint | Description |\n| :--- | :--- | :--- |\n| \`GET\` | \`/api/v1/documents\` | List all active documents |\n| \`POST\` | \`/api/v1/parse\` | Parse uploaded binary file |\n| \`POST\` | \`/api/v1/export\` | Export formatted document |\n\n### Response Format\n\n\`\`\`json\n{\n  "status": "success",\n  "statusCode": 200,\n  "data": {\n    "documentId": "doc_92817",\n    "fileType": "XLSX"\n  }\n}\n\`\`\``;
        } else if (tmpl.id === 'sprint') {
          mdCode = `# Sprint Release Notes — v2.5.0\n\n**Release Date:** October 2026  \n**Status:** Production Ready  \n\n## Key Improvements\n\n- Fixed text boundary overflow for PowerPoint presentation slides.\n- Added Deselect button and multi-selection for Excel rows and columns.\n- Made Markdown and HTML insert dropdowns scrollable with zero outside duplicates.\n- Fixed live previews for single-file HTML and Markdown.\n- Ensured 3 max toast notifications with automatic dismiss of previous top.\n- Implemented dynamic template auto-selection based on file extension.\n\n## Contributors\n\n- @Engineering Team\n- @UI Architecture`;
        } else if (tmpl.id === 'checklist') {
          mdCode = `# ${docTitle} — Task Checklist\n\n## Release Readiness Checklist\n\n- [x] PowerPoint slide card boundary containment\n- [x] Auto-fit text option and warning pill\n- [x] Excel select multiple (Row & Column together)\n- [x] Excel deselect button\n- [x] High-contrast row and header text visibility\n- [x] Markdown scrollable dropdown and unique tools\n- [x] Markdown live preview fix\n- [x] HTML scrollable dropdown and unique tools\n- [x] HTML formatter and minifier fix\n- [x] HTML live web preview fix\n- [x] Toast notification max 3 stack with auto top-close\n- [x] Auto-change template on extension selection\n- [ ] Final multi-device responsive verification`;
        } else {
          mdCode = `# ${docTitle}\n\nStart writing in markdown...`;
        }
        content = `<pre class="md-code-view" style="font-family:'Fira Code',Consolas,monospace;font-size:13.5px;line-height:1.6;white-space:pre-wrap;word-break:break-all;margin:0;background:transparent;border:none;padding:0;">${escHtml(mdCode)}</pre>`;
      }
      // Handle TXT templates
      else if (ext === 'txt') {
        const text = tmpl.content || `Notes for ${docTitle}\nCreated: ${new Date().toLocaleDateString()}\n`;
        content = text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>');
      }

      const fullName = `${docTitle}.${ext}`;
      const duplicateOpen = window.DocFlow.UI.Tabs.list.some(t => t.name.toLowerCase() === fullName.toLowerCase());
      const duplicateRecent = Recent.getAll().some(r => r.name.toLowerCase() === fullName.toLowerCase());
      if (duplicateOpen || duplicateRecent) {
        showToast(`A file named "${fullName}" already exists. Please choose a different name.`, 'error');
        return;
      }

      closeModal('#newDocModal');

      const tab = window.DocFlow.UI.Tabs.create(fullName, content, ext.toUpperCase(), 'edit');
      window.DocFlow.UI.Tabs.activateTab(tab);
      setTimeout(() => {
        if (!document.body.classList.contains('docx-mode')) {
          window.DocFlow.Editor?.resetHistoryForTab?.(content);
          window.DocFlow.Editor?.setCursorToStart?.();
        }
      }, 50);

      Recent.add({
        name: fullName,
        type: ext.toUpperCase(),
        mode: 'edit',
        content: content,
        size: new Blob([content || '']).size
      });

      showToast(`Created new ${ext.toUpperCase()} document "${fullName}"`, 'success');
    }
  }

  // Keyboard Shortcuts Setup
  function initKeyboardShortcuts() {
    document.addEventListener('keydown', e => {
      // Escape closes open modals, search bar, outline, dropdowns
      if (e.key === 'Escape') {
        $$('.modal-overlay.show').forEach(m => closeModal(m));
        $('#saveDropdown')?.classList.remove('show');
        window.DocFlow.Find?.closeOutline();
        window.DocFlow.Find?.closeFindBar();
        window.DocFlow.UI?.closeAllPopovers?.();
        if (window.DocFlow?.Editor?.focusEditor && window.DocFlow?.currentMode === 'edit') {
          window.DocFlow.Editor.focusEditor();
        }
        return;
      }

      const target = e.target;
      const isInsideModal = target.closest && target.closest('.modal-overlay');
      if (isInsideModal) return;

      if (e.ctrlKey || e.metaKey) {
        if (e.key === '\\') {
          e.preventDefault();
          openModal('#clearFormatModal');
          return;
        }
        const k = e.key.toLowerCase();
        switch (k) {
          case 'o':
            e.preventDefault();
            $('#openBtn')?.click();
            break;
          case 's':
            e.preventDefault();
            if (window.DocFlow.currentMode === 'view') {
              window.DocFlow.PDF?.downloadCurrentPdf?.();
            } else if (window.DocFlow.currentMode === 'edit') {
              $('#saveDropdown')?.classList.toggle('show');
            } else {
              showToast('Open a document to save', 'warning');
            }
            break;
          case 'p':
            e.preventDefault();
            if (window.DocFlow.currentMode === 'view' && window.DocFlow.PDF?.printCurrentPdf) {
              window.DocFlow.PDF.printCurrentPdf();
            } else {
              triggerPrint();
            }
            break;
          case 'f':
            e.preventDefault();
            window.DocFlow.Find?.toggleFindBar();
            break;
          case 'h':
            e.preventDefault();
            window.DocFlow.Find?.openFindBar(true);
            break;
          case 'a':
            if (isPptxDocument() && !document.querySelector('.excel-spreadsheet-container')) {
              if (e.target && (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA' || e.target.closest?.('.slide-speaker-notes, .doc-note-body, .excel-note-body, .doc-shape-text-editor, .doc-note-title'))) {
                return;
              }
              const slides = Array.from(document.querySelectorAll('#editor .pptx-slide-wrapper'));
              const activeWrap = e.target.closest?.('.pptx-slide-wrapper') || slides[currentActiveSlideIndex] || slides[0];
              const card = activeWrap?.querySelector?.('.pptx-slide-card') || document.querySelector('#editor .pptx-slide-card');
              if (card) {
                e.preventDefault();
                e.stopPropagation();
                if (card.childNodes.length === 0) {
                  const p = document.createElement('p');
                  p.innerHTML = '<br>';
                  card.appendChild(p);
                }
                if (!document.body.classList.contains('reading-mode')) {
                  try { card.focus({ preventScroll: true }); } catch (_) { }
                }
                const range = document.createRange();
                range.selectNodeContents(card);
                const sel = window.getSelection();
                if (sel) {
                  sel.removeAllRanges();
                  sel.addRange(range);
                }
              }
            }
            break;
          case 'b':
            if (window.DocFlow.currentMode === 'edit' && !document.body.classList.contains('reading-mode')) {
              e.preventDefault();
              window.DocFlow.Editor?.execCmd?.('bold');
            }
            break;
          case 'i':
            if (window.DocFlow.currentMode === 'edit' && !document.body.classList.contains('reading-mode')) {
              e.preventDefault();
              window.DocFlow.Editor?.execCmd?.('italic');
            }
            break;
          case 'u':
            if (window.DocFlow.currentMode === 'edit' && !document.body.classList.contains('reading-mode')) {
              e.preventDefault();
              window.DocFlow.Editor?.execCmd?.('underline');
            }
            break;
          case 'z':
            if (document.body.classList.contains('reading-mode')) {
              e.preventDefault();
              return;
            }
            if (e.target && (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA' || e.target.closest?.('.doc-note-body, .excel-note-body, .doc-shape-text-editor, .doc-note-title'))) {
              return; // Allow native form input and note/shape undo
            }
            if (document.body.classList.contains('docx-mode')) {
              if (e.target && e.target.closest && e.target.closest('#workspace')) {
                return; // Handled by wordpage.html onDocKeydown
              }
              e.preventDefault();
              if (e.shiftKey) window.DocEditor?.redo?.();
              else window.DocEditor?.undo?.();
              return;
            }
            e.preventDefault();
            if (window.DocFlow.currentMode === 'view' && window.DocFlow.PDF?.undoPdf) {
              window.DocFlow.PDF.undoPdf();
            } else if (e.shiftKey) {
              window.DocFlow.Editor?.redo?.();
            } else {
              window.DocFlow.Editor?.undo?.();
            }
            break;
          case 'y':
            if (document.body.classList.contains('reading-mode')) {
              e.preventDefault();
              return;
            }
            if (e.target && (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA' || e.target.closest?.('.doc-note-body, .excel-note-body, .doc-shape-text-editor, .doc-note-title'))) {
              return; // Allow native form input and note/shape redo
            }
            if (document.body.classList.contains('docx-mode')) {
              if (e.target && e.target.closest && e.target.closest('#workspace')) {
                return; // Handled by wordpage.html onDocKeydown
              }
              e.preventDefault();
              window.DocEditor?.redo?.();
              return;
            }
            e.preventDefault();
            if (window.DocFlow.currentMode === 'view' && window.DocFlow.PDF?.redoPdf) {
              window.DocFlow.PDF.redoPdf();
            } else {
              window.DocFlow.Editor?.redo?.();
            }
            break;
          case 'a': {
            const noteOrShapeBody = e.target.closest?.('.doc-note-body, .excel-note-body, .doc-shape-text-editor, .doc-note-title');
            if (noteOrShapeBody) {
              e.preventDefault();
              e.stopPropagation();
              const range = document.createRange();
              range.selectNodeContents(noteOrShapeBody);
              const sel = window.getSelection();
              sel.removeAllRanges();
              sel.addRange(range);
              return;
            }
            const excelContainer = document.querySelector('.excel-spreadsheet-container');
            if (excelContainer && window.DocFlow.currentMode === 'edit') {
              e.preventDefault();
              const table = excelContainer.querySelector('.excel-grid-table');
              if (table) {
                const allTds = table.querySelectorAll('tbody td');
                allTds.forEach(td => td.classList.add('excel-cell-selected'));
                showToast(`Selected all ${allTds.length} spreadsheet cells`, 'info');
                window.DocFlow.Editor?.updateToolbarState?.();
              }
            }
            break;
          }
          case 'w':
            e.preventDefault();
            if (window.DocFlow.UI.Tabs.activeId) {
              window.DocFlow.UI.Tabs.close(window.DocFlow.UI.Tabs.activeId);
            }
            break;
          case 'tab':
            e.preventDefault();
            const tabs = window.DocFlow.UI.Tabs.list;
            const currentIdx = tabs.findIndex(t => t.id === window.DocFlow.UI.Tabs.activeId);
            if (currentIdx !== -1) {
              if (e.shiftKey) {
                if (currentIdx > 0) window.DocFlow.UI.Tabs.switchTo(tabs[currentIdx - 1].id);
              } else {
                if (currentIdx < tabs.length - 1) window.DocFlow.UI.Tabs.switchTo(tabs[currentIdx + 1].id);
              }
            }
            break;
        }
      }
    });
  }

  // Standalone Print Handler (File Menu, Mobile Buttons & Ctrl+P)
  function isMobilePrintEnv() {
    return window.innerWidth <= 768 ||
      (window.matchMedia && window.matchMedia('(pointer: coarse)').matches) ||
      ('ontouchstart' in window) ||
      (navigator.maxTouchPoints > 0) ||
      /Android|iPhone|iPad|iPod|Mobile/i.test(navigator.userAgent);
  }

  function cleanupPrintArtifacts() {
    if (window._dfDeferredPrintCleanupTimer) {
      clearTimeout(window._dfDeferredPrintCleanupTimer);
      window._dfDeferredPrintCleanupTimer = null;
    }
    window._dfPrintPreparedAt = 0;
    window._dfPrintSessionStartedAt = 0;
    document.documentElement.classList.remove('df-printing-docx');
    const wm = document.getElementById('dfPrintFixedWatermark');
    if (wm) wm.remove();
    const ed = $('#editor');
    if (ed && 'dfPrePrintPadding' in ed.dataset) {
      if (ed.dataset.dfPrePrintPadding) ed.style.padding = ed.dataset.dfPrePrintPadding;
      delete ed.dataset.dfPrePrintPadding;
    }
    document.body.classList.remove('print-excel-mode', 'print-excel-landscape', 'print-pptx-mode', 'print-pptx-current', 'print-pptx-all');
    document.getElementById('dfExcelPrintPageStyle')?.remove();
    document.getElementById('dfExcelPrintArea')?.remove();
    document.getElementById('dfPptxPrintPageStyle')?.remove();
    document.getElementById('dfDocPrintPageStyle')?.remove();
  }

  function scheduleSafeAfterPrintCleanup() {
    const startedAt = window._dfPrintSessionStartedAt || 0;
    const elapsed = startedAt ? (Date.now() - startedAt) : 9999;
    if (isMobilePrintEnv() && startedAt && elapsed < 500) {
      // Android Chrome often fires afterprint immediately after invoking native Print Spooler
      // before the snapshot completes; defer cleanup briefly until spooler captures or focus returns.
      if (window._dfDeferredPrintCleanupTimer) clearTimeout(window._dfDeferredPrintCleanupTimer);
      window._dfDeferredPrintCleanupTimer = setTimeout(() => {
        cleanupPrintArtifacts();
      }, 2600);
      return;
    }
    cleanupPrintArtifacts();
  }

  function invokeSystemPrint() {
    if (window._dfDeferredPrintCleanupTimer) {
      clearTimeout(window._dfDeferredPrintCleanupTimer);
      window._dfDeferredPrintCleanupTimer = null;
    }
    $$('.modal-overlay.show').forEach(m => m.classList.remove('show'));
    if (window.DocFlow?.UI?.closeAllPopovers) {
      try { window.DocFlow.UI.closeAllPopovers(); } catch (_) { }
    }
    const ae = document.activeElement;
    if (ae && ae !== document.body && (ae.isContentEditable || ae.tagName === 'INPUT' || ae.tagName === 'TEXTAREA' || ae.tagName === 'SELECT') && typeof ae.blur === 'function') {
      try { ae.blur(); } catch (_) { }
    }
    void document.body.offsetHeight;
    window._dfPrintPreparedAt = Date.now();
    window._dfPrintSessionStartedAt = Date.now();
    window.print();
  }

  function triggerPrint() {
    if (window.DocFlow.currentMode === 'closed' || window.DocFlow.currentMode === 'empty' || !window.DocFlow.UI?.Tabs?.activeId) {
      showToast('Open a document first to print', 'info');
      return;
    }
    cleanupPrintArtifacts();
    if (window.DocFlow?.UI?.closeAllPopovers) {
      window.DocFlow.UI.closeAllPopovers();
    }
    if (window.DocFlow.currentMode === 'view' && window.DocFlow.PDF?.printCurrentPdf) {
      window.DocFlow.PDF.printCurrentPdf();
      return;
    }
    if (!document.body.classList.contains('docx-mode') && window.DocFlow.currentMode === 'edit') {
      document.documentElement.classList.remove('df-printing-docx');
      const ew = $('#editorWrap');
      if (ew) {
        ew.classList.add('visible');
        ew.style.display = '';
      }
    }
    const excelContainer = document.querySelector('.excel-spreadsheet-container');
    if (excelContainer) {
      // Excel Document Print Modal Prompt (Bugs 1 & 2)
      const selectedCells = Array.from(excelContainer.querySelectorAll('td.excel-cell-selected'));
      const hasSelection = selectedCells.length > 0;
      const selDesc = $('#excelPrintSelectionDesc');
      if (selDesc) {
        if (hasSelection) {
          selDesc.textContent = `Prints only the currently selected cell range (${selectedCells.length} cells).`;
          const selRadio = $('#excelPrintScopeSelection');
          if (selRadio) selRadio.checked = true;
        } else {
          selDesc.textContent = 'No cell range currently selected (click and drag cells to select a range).';
          const sheetRadio = $('#excelPrintScopeSheet');
          if (sheetRadio) sheetRadio.checked = true;
        }
      }
      openModal('#excelPrintModal');
      return;
    }
    if (isPptxDocument()) {
      const slides = Array.from(document.querySelectorAll('#editor .pptx-slide-wrapper'));
      const total = slides.length || document.querySelectorAll('#editor .pptx-slide-card').length || 1;
      const curNum = Math.min(total, Math.max(1, currentActiveSlideIndex + 1));
      const curDesc = $('#pptxPrintCurrentDesc');
      const allDesc = $('#pptxPrintAllDesc');
      if (curDesc) curDesc.textContent = `Prints only the active slide (Slide ${curNum} of ${total}).`;
      if (allDesc) allDesc.textContent = `Prints all ${total} slide${total === 1 ? '' : 's'} (one slide card per page).`;
      const allRadio = $('#pptxPrintScopeAll');
      if (allRadio) allRadio.checked = true;
      openModal('#pptxPrintModal');
      return;
    }
    if (document.body.classList.contains('docx-mode')) {
      document.documentElement.classList.add('df-printing-docx');
      window.DocFlow.ImageManager?.deselectImage?.();
      window.DocFlow.ImageManager?.deselectLine?.();
      try {
        if (window.DocEditor?.paginateNow) window.DocEditor.paginateNow();
      } catch (_) { }
    }
    setupDynamicDocPrintStyle();
    invokeSystemPrint();
  }

  function doExcelBoundedPrint(scope = 'content') {
    cleanupPrintArtifacts();
    const excelContainer = document.querySelector('.excel-spreadsheet-container');
    const table = excelContainer?.querySelector('.excel-grid-table');
    if (!table) {
      invokeSystemPrint();
      return;
    }

    let candidateCells = [];
    if (scope === 'selection') {
      candidateCells = Array.from(table.querySelectorAll('td.excel-cell-selected'));
      if (!candidateCells.length && window._activeExcelCell) {
        candidateCells = [window._activeExcelCell];
      }
    } else {
      candidateCells = Array.from(table.querySelectorAll('tbody td')).filter(td => {
        return (td.textContent || '').trim().length > 0 ||
          td.dataset.customFill === 'true' ||
          (td.style.backgroundColor && td.style.backgroundColor !== 'transparent') ||
          td.querySelector('img, svg, canvas, .excel-text-highlight');
      });
    }

    const rowIndices = candidateCells.map(c => (c.closest('tr')?.sectionRowIndex ?? -1) + 1).filter(r => r > 0);
    const colIndices = candidateCells.map(c => c.cellIndex).filter(c => c > 0);

    const minRow = (scope === 'selection' && rowIndices.length) ? Math.min(...rowIndices) : 1;
    const maxRow = rowIndices.length ? Math.max(...rowIndices) : 5;
    const minCol = (scope === 'selection' && colIndices.length) ? Math.min(...colIndices) : 1;
    const maxCol = colIndices.length ? Math.max(...colIndices) : 5;

    const allThs = Array.from(table.querySelectorAll('thead th.excel-col-hdr'));
    const allTrs = Array.from(table.querySelectorAll('tbody tr'));

    const headerThs = allThs.slice(minCol - 1, maxCol);
    const bodyTrs = allTrs.slice(minRow - 1, maxRow);

    const oldPrintArea = document.getElementById('dfExcelPrintArea');
    if (oldPrintArea) oldPrintArea.remove();

    const printArea = document.createElement('div');
    printArea.id = 'dfExcelPrintArea';
    printArea.className = 'excel-print-isolated-area';

    let tableHtml = `<table class="excel-grid-table" style="width:100% !important;border-collapse:collapse !important;table-layout:auto !important;zoom:1 !important;">`;
    tableHtml += `<thead><tr><th class="excel-corner" style="padding:6px 10px;border:1px solid #94a3b8;font-weight:700;background:#f1f5f9;color:#0f172a;text-align:center;">#</th>`;
    headerThs.forEach(th => {
      tableHtml += `<th class="excel-col-hdr" style="padding:6px 10px;border:1px solid #94a3b8;font-weight:700;background:#f1f5f9;color:#0f172a;text-align:center;">${th.textContent}</th>`;
    });
    tableHtml += `</tr></thead><tbody>`;

    bodyTrs.forEach((tr, idx) => {
      const rowNum = minRow + idx;
      const tds = Array.from(tr.querySelectorAll('td')).slice(minCol - 1, maxCol);
      tableHtml += `<tr><th class="excel-row-hdr" style="padding:6px 10px;border:1px solid #94a3b8;font-weight:700;background:#f1f5f9;color:#0f172a;text-align:center;">${rowNum}</th>`;
      tds.forEach(td => {
        const bg = td.style.backgroundColor || (td.dataset.customFill === 'true' ? '#fbbf24' : 'inherit');
        const color = td.style.color || 'inherit';
        const fw = td.style.fontWeight || 'inherit';
        const fs = td.style.fontStyle || 'inherit';
        const ta = td.style.textAlign || 'inherit';
        tableHtml += `<td style="padding:6px 10px;border:1px solid #94a3b8;background-color:${bg};color:${color};font-weight:${fw};font-style:${fs};text-align:${ta};">${td.innerHTML}</td>`;
      });
      tableHtml += `</tr>`;
    });
    tableHtml += `</tbody></table>`;
    printArea.innerHTML = tableHtml;

    // Issue 2: Include spreadsheet charts in printed output
    const charts = excelContainer.querySelectorAll('.doc-chart-container');
    if (charts.length) {
      const chartDock = document.createElement('div');
      chartDock.className = 'excel-print-chart-dock';
      chartDock.style.cssText = 'margin-top:24px;display:flex;flex-direction:column;gap:20px;page-break-inside:avoid;break-inside:avoid;';
      charts.forEach(chart => {
        const clone = chart.cloneNode(true);
        const origCanvases = chart.querySelectorAll('canvas');
        const cloneCanvases = clone.querySelectorAll('canvas');
        origCanvases.forEach((origC, idx) => {
          const cc = cloneCanvases[idx];
          if (!cc) return;
          try {
            const dataUrl = origC.toDataURL('image/png');
            if (dataUrl && dataUrl.startsWith('data:image/')) {
              const img = document.createElement('img');
              img.src = dataUrl;
              img.alt = 'Chart';
              img.style.cssText = 'max-width:100%;height:auto;display:block;';
              cc.replaceWith(img);
            }
          } catch (_) { }
        });
        clone.style.margin = '16px auto';
        clone.style.maxWidth = '100%';
        chartDock.appendChild(clone);
      });
      printArea.appendChild(chartDock);
    }

    document.body.appendChild(printArea);

    const numCols = headerThs.length || 5;
    const scale = numCols > 8 ? Math.max(0.45, 8 / numCols).toFixed(2) : '1';

    let style = document.getElementById('dfExcelPrintPageStyle');
    if (!style) {
      style = document.createElement('style');
      style.id = 'dfExcelPrintPageStyle';
      document.head.appendChild(style);
    }
    style.textContent = `
      @media print {
        @page { size: auto; margin: 8mm; }
        html, body {
          display: block !important;
          position: static !important;
          width: auto !important;
          height: auto !important;
          overflow: visible !important;
          background: #ffffff !important;
        }
        body.print-excel-mode .topbar,
        body.print-excel-mode .toolbar,
        body.print-excel-mode .ribbon-container,
        body.print-excel-mode .mobile-ribbon-bar,
        body.print-excel-mode .floating-add-menu,
        body.print-excel-mode .tab-bar,
        body.print-excel-mode .statusbar,
        body.print-excel-mode .outline-panel,
        body.print-excel-mode .find-bar,
        body.print-excel-mode .read-mode-action-bar,
        body.print-excel-mode .modal-overlay,
        body.print-excel-mode .toast-container,
        body.print-excel-mode #wordpageApp,
        body.print-excel-mode #pdfWrap,
        body.print-excel-mode #mainContent,
        body.print-excel-mode .main-content,
        body.print-excel-mode .editor-wrap,
        body.print-excel-mode #editorWrap,
        body.print-excel-mode #editor,
        body.print-excel-mode .editor-page,
        body.print-excel-mode .excel-spreadsheet-container,
        body.print-excel-mode .excel-formula-bar,
        body.print-excel-mode .excel-equation-bar { display: none !important; visibility: hidden !important; }
        body.print-excel-mode #dfExcelPrintArea {
          display: block !important;
          visibility: visible !important;
          width: 100% !important;
          margin: 0 !important;
          padding: 0 !important;
          overflow: visible !important;
          position: static !important;
        }
        body.print-excel-mode #dfExcelPrintArea table {
          width: 100% !important;
          max-width: 100% !important;
          border-collapse: collapse !important;
          font-size: 11pt !important;
          zoom: ${scale} !important;
        }
        body.print-excel-mode #dfExcelPrintArea th,
        body.print-excel-mode #dfExcelPrintArea td {
          border: 1px solid #94a3b8 !important;
          padding: 6px 10px !important;
          page-break-inside: avoid !important;
        }
        body.print-excel-mode #dfExcelPrintArea .excel-print-chart-dock {
          display: flex !important;
          margin-top: 24px !important;
          page-break-inside: avoid !important;
          break-inside: avoid !important;
        }
        body.print-excel-mode #dfExcelPrintArea .doc-chart-container {
          page-break-inside: avoid !important;
          break-inside: avoid !important;
          box-shadow: none !important;
          border: 1px solid #cbd5e1 !important;
          margin: 12px auto !important;
        }
      }
    `;

    document.body.classList.add('print-excel-mode');
    invokeSystemPrint();
  }

  // Hook up Excel Print Modal Buttons
  $('#excelPrintCancelBtn')?.addEventListener('click', () => {
    closeModal('#excelPrintModal');
  });

  $('#excelPrintConfirmBtn')?.addEventListener('click', () => {
    const scope = document.querySelector('input[name="excelPrintScope"]:checked')?.value || 'content';
    closeModal('#excelPrintModal', { skipFocus: true });
    doExcelBoundedPrint(scope);
  });

  function doPptxPrint(scope = 'all') {
    cleanupPrintArtifacts();
    const editor = $('#editor');
    if (!editor || !isPptxDocument()) {
      invokeSystemPrint();
      return;
    }
    window.DocFlow.ImageManager?.deselectImage?.();
    window.DocFlow.ImageManager?.deselectLine?.();
    document.querySelectorAll('.slide-plus-menu.open').forEach(m => m.classList.remove('open'));
    $('#pptxSidebarAddPopover')?.classList.remove('show');
    if (window.DocFlow?.UI?.closeAllPopovers) window.DocFlow.UI.closeAllPopovers();

    updatePptSidebar();
    const slides = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));
    if (slides.length > 0 && !editor.querySelector('.pptx-slide-wrapper.active-slide')) {
      const target = slides[currentActiveSlideIndex] || slides[0];
      target?.classList.add('active-slide');
    }

    let style = document.getElementById('dfPptxPrintPageStyle');
    if (!style) {
      style = document.createElement('style');
      style.id = 'dfPptxPrintPageStyle';
      document.head.appendChild(style);
    }
    style.textContent = `
      @media print {
        @page { size: landscape; margin: 8mm; }
      }
    `;

    document.body.classList.remove('print-pptx-mode', 'print-pptx-current', 'print-pptx-all');
    document.body.classList.add('print-pptx-mode', scope === 'current' ? 'print-pptx-current' : 'print-pptx-all');

    invokeSystemPrint();
  }

  $('#pptxPrintCancelBtn')?.addEventListener('click', () => {
    closeModal('#pptxPrintModal');
  });

  $('#pptxPrintConfirmBtn')?.addEventListener('click', () => {
    const scope = document.querySelector('input[name="pptxPrintScope"]:checked')?.value || 'all';
    closeModal('#pptxPrintModal', { skipFocus: true });
    doPptxPrint(scope);
  });

  function setupDynamicDocPrintStyle() {
    document.getElementById('dfDocPrintPageStyle')?.remove();
    if (document.body.classList.contains('print-pptx-mode') || document.body.classList.contains('print-excel-mode')) {
      return;
    }
    const style = document.createElement('style');
    style.id = 'dfDocPrintPageStyle';
    if (document.body.classList.contains('docx-mode')) {
      const cfg = window.DocEditor?.getSettings?.()?.config || { pageW: 210, pageH: 297, fullSize: false };
      const w = Math.max(80, Number(cfg.pageW) || 210);
      const h = Math.max(80, Number(cfg.pageH) || 297);
      if (cfg.fullSize) {
        style.textContent = `@media print { @page { size: ${w}mm ${h}mm; margin: 14mm 15mm; } }`;
      } else {
        style.textContent = `@media print { @page { size: ${w}mm ${h}mm; margin: 0; } }`;
      }
    } else if (!isExcelExtensionDoc() && !isPptxDocument() && !isPdfExtensionDoc()) {
      const ed = $('#editor');
      const isLand = !!(ed && (ed.classList.contains('orientation-landscape') || ed.classList.contains('landscape-page')));
      const activeSize = document.querySelector('#pageSizePopover .margin-opt-item.active')?.dataset?.size || 'a4';
      const sizeMap = { letter: 'letter', legal: 'legal', a4: 'A4', a3: 'A3', a5: 'A5', b5: 'B5', executive: '7.25in 10.5in' };
      const sz = sizeMap[activeSize] || 'A4';
      const bgStyle = (ed && ed.style.backgroundColor && ed.style.backgroundColor !== 'transparent')
        ? `#editor.editor-page { background-color: ${ed.style.backgroundColor} !important; }`
        : '';
      const resetStyle = `#editor.editor-page, #editor.editor-page:focus { padding: 0 !important; box-shadow: none !important; border: none !important; outline: 0 none transparent !important; outline-width: 0 !important; }`;
      style.textContent = `@media print { @page { size: ${sz} ${isLand ? 'landscape' : 'portrait'}; margin: 14mm 15mm; } ${resetStyle} ${bgStyle} }`;
    }
    if (style.textContent) document.head.appendChild(style);
  }

  // Multi-Page Print Watermark Replicator & Dynamic Page Geometry
  window.addEventListener('beforeprint', () => {
    const recentlyPrepared = Date.now() - (window._dfPrintPreparedAt || 0) < 1500;
    window.DocFlow.ImageManager?.deselectImage?.();
    window.DocFlow.ImageManager?.deselectLine?.();
    if (document.body.classList.contains('docx-mode')) {
      document.documentElement.classList.add('df-printing-docx');
      if (!recentlyPrepared && window.DocEditor?.paginateNow) {
        window.DocEditor.paginateNow();
      }
    }
    const ed = $('#editor');
    if (ed && window.DocFlow.currentMode !== 'view' && !isExcelExtensionDoc() && !isPptxDocument() && !isPdfExtensionDoc()) {
      if (!('dfPrePrintPadding' in ed.dataset)) {
        ed.dataset.dfPrePrintPadding = ed.style.padding || '';
      }
      ed.style.removeProperty('padding');
    }
    if (!recentlyPrepared && window.DocFlow.currentMode !== 'view' && !isPdfExtensionDoc()) {
      setupDynamicDocPrintStyle();
    }
    const existing = document.getElementById('dfPrintFixedWatermark');
    if (existing) existing.remove();
    if (window.DocFlow.activeWatermark && window.DocFlow.activeWatermark.text && window.DocFlow.activeWatermark.text !== 'none') {
      const wm = document.createElement('div');
      wm.id = 'dfPrintFixedWatermark';
      wm.className = 'print-watermark-page';
      wm.innerHTML = buildWatermarkHtml(window.DocFlow.activeWatermark);
      document.body.appendChild(wm);
    }
  });

  window.addEventListener('afterprint', () => {
    scheduleSafeAfterPrintCleanup();
  });

  if (window.matchMedia) {
    try {
      const mqlPrint = window.matchMedia('print');
      const onPrintMediaChange = (e) => {
        if (!e.matches && window._dfPrintSessionStartedAt) {
          scheduleSafeAfterPrintCleanup();
        }
      };
      if (typeof mqlPrint.addEventListener === 'function') mqlPrint.addEventListener('change', onPrintMediaChange);
      else if (typeof mqlPrint.addListener === 'function') mqlPrint.addListener(onPrintMediaChange);
    } catch (_) { }
  }

  const safetyCleanupAfterMobilePrintReturn = () => {
    if (!window._dfPrintSessionStartedAt) return;
    if (document.visibilityState && document.visibilityState !== 'visible') return;
    if ((Date.now() - window._dfPrintSessionStartedAt) < 400) return;
    cleanupPrintArtifacts();
  };
  document.addEventListener('visibilitychange', safetyCleanupAfterMobilePrintReturn);
  window.addEventListener('focus', safetyCleanupAfterMobilePrintReturn);

  // Ribbon Tab Switching & Control Coordination
  function switchRibbonTab(tabName) {
    if (window.innerWidth <= 768 || window.matchMedia('(pointer: coarse)').matches || ('ontouchstart' in window) || (navigator.maxTouchPoints > 0)) {
      const ed = $('#editor');
      if (document.activeElement && (document.activeElement === ed || document.activeElement.isContentEditable || document.activeElement.closest?.('#editor, .excel-grid-table'))) {
        document.activeElement.blur();
      }
    }
    $$('.ribbon-tab-btn').forEach(btn => {
      const isActive = btn.dataset.ribbon === tabName;
      btn.classList.toggle('active', isActive);
      btn.setAttribute('aria-selected', isActive ? 'true' : 'false');
    });

    const panelMap = {
      file: '#ribbonPanelFile',
      home: '#ribbonPanelHome',
      insert: '#ribbonPanelInsert',
      layout: '#ribbonPanelLayout',
      view: '#ribbonPanelView',
      ppt: '#ribbonPanelPpt',
      excel: '#ribbonPanelExcel',
      pdf: '#ribbonPanelPdf',
      md: '#ribbonPanelMd',
      html: '#ribbonPanelHtml'
    };

    $$('.ribbon-panel').forEach(p => p.classList.remove('active'));
    const target = $(panelMap[tabName]);
    if (target) {
      target.classList.add('active');
      if (window.DocFlow?.UI?.balanceRibbonPanel) {
        window.DocFlow.UI.balanceRibbonPanel(target);
      }
      window.DocFlow?.updateWordOnlyTools?.();
    }
  }

  // Zoom Management (Document-only scaling; focal-preserving across all 6 editors without mutating content/Excel structure)
  let currentZoom = 100;
  function setEditorZoom(val, opts = {}) {
    if (window.DocFlow?.currentMode === 'view' && window.DocFlow?.PDF?.setPdfZoom && !opts?._fromPdf) {
      window.DocFlow.PDF.setPdfZoom(val, opts);
      return;
    }

    currentZoom = Math.min(300, Math.max(50, Math.round(Number(val) || 100)));
    const scale = currentZoom / 100;
    const previewModal = document.getElementById('codePreviewModal');
    if (previewModal && previewModal.classList.contains('show')) {
      const mdArea = document.getElementById('mdPreviewRenderedArea');
      const iframe = document.getElementById('codePreviewIframe');
      if (mdArea && mdArea.style.display !== 'none') {
        const prevScale = mdArea._dfPreviewZoom || 1;
        const r = mdArea.getBoundingClientRect();
        const fx = (opts && typeof opts.focalX === 'number') ? (opts.focalX - r.left) : r.width / 2;
        const fy = (opts && typeof opts.focalY === 'number') ? (opts.focalY - r.top) : r.height / 2;
        const docX = (mdArea.scrollLeft + fx) / prevScale;
        const docY = (mdArea.scrollTop + fy) / prevScale;
        mdArea.style.zoom = scale === 1 ? '' : String(scale);
        mdArea._dfPreviewZoom = scale;
        mdArea.scrollLeft = Math.max(0, docX * scale - fx);
        mdArea.scrollTop = Math.max(0, docY * scale - fy);
      } else if (iframe && iframe.style.display !== 'none') {
        try {
          const iBody = iframe.contentDocument?.body;
          if (iBody) iBody.style.zoom = scale === 1 ? '' : String(scale);
        } catch (_) {}
      }
      const label = $('#editorZoomLabel');
      if (label) label.textContent = `${currentZoom}%`;
      if (!opts || !opts.quiet) {
        showToast(currentZoom === 100 ? 'Restored zoom to 100%' : `Zoom: ${currentZoom}%`, 'info');
      }
      return;
    }

    const isDocx = document.body.classList.contains('docx-mode');
    const edWrap = $('#editorWrap');
    const page = $('.editor-page');
    const excelContainer = page ? page.querySelector('.excel-spreadsheet-container') : null;
    const excelViewport = excelContainer ? excelContainer.querySelector('.excel-sheet-viewport') : null;
    const excelTable = page ? page.querySelector('.excel-grid-table') : null;

    document.body.classList.toggle('doc-zoomed', currentZoom !== 100);

    if (isDocx && window.DocEditor?.setZoom) {
      if (edWrap) {
        delete edWrap.dataset.excelZoom;
        edWrap.style.removeProperty('--df-excel-zoom');
      }
      window.DocEditor.setZoom(currentZoom, opts);
    } else if (excelTable && (isExcelExtensionDoc() || edWrap?.classList.contains('is-excel-mode'))) {
      if (page) {
        page.style.transform = '';
        page.style.transformOrigin = '';
        page.style.marginBottom = '';
        page.style.marginRight = '';
        page._dfZoomScale = 1;
      }
      // Clean any legacy transform off the serialized table DOM
      if (excelTable.style.transform) excelTable.style.transform = '';
      if (excelTable.style.transformOrigin) excelTable.style.transformOrigin = '';

      const vp = excelViewport || edWrap;
      const prevScale = (edWrap && edWrap._dfExcelScale) ? edWrap._dfExcelScale : 1;
      let fx = null, fy = null, vpRect = null;
      if (vp) {
        vpRect = vp.getBoundingClientRect();
        if (opts && typeof opts.focalX === 'number' && typeof opts.focalY === 'number') {
          fx = opts.focalX - vpRect.left;
          fy = opts.focalY - vpRect.top;
        } else {
          const actCell = (window._activeExcelCell && vp.contains(window._activeExcelCell)) ? window._activeExcelCell : vp.querySelector('td.excel-cell-selected');
          if (actCell) {
            const cr = actCell.getBoundingClientRect();
            if (cr.bottom >= vpRect.top && cr.top <= vpRect.bottom && cr.right >= vpRect.left && cr.left <= vpRect.right) {
              fx = (cr.left + cr.width / 2) - vpRect.left;
              fy = (cr.top + cr.height / 2) - vpRect.top;
            }
          }
        }
        if (fx === null) fx = vpRect.width / 2;
        if (fy === null) fy = vpRect.height * 0.4;
      }

      const prevDocX = vp ? (vp.scrollLeft + fx) / prevScale : 0;
      const prevDocY = vp ? (vp.scrollTop + fy) / prevScale : 0;

      if (edWrap) {
        edWrap._dfExcelScale = scale;
        if (scale === 1) {
          delete edWrap.dataset.excelZoom;
          edWrap.style.removeProperty('--df-excel-zoom');
        } else {
          edWrap.dataset.excelZoom = String(currentZoom);
          edWrap.style.setProperty('--df-excel-zoom', String(scale));
        }
      }

      if (vp) {
        vp.scrollLeft = Math.max(0, prevDocX * scale - fx);
        vp.scrollTop = Math.max(0, prevDocY * scale - fy);
      }
    } else if (page) {
      if (edWrap) {
        delete edWrap.dataset.excelZoom;
        edWrap.style.removeProperty('--df-excel-zoom');
        edWrap._dfExcelScale = 1;
      }

      const prevScale = page._dfZoomScale || 1;
      const wrapRect = edWrap ? edWrap.getBoundingClientRect() : { left: 0, top: 0, right: window.innerWidth, bottom: window.innerHeight, width: window.innerWidth, height: window.innerHeight };
      let focusViewX = (opts && typeof opts.focalX === 'number') ? opts.focalX : null;
      let focusViewY = (opts && typeof opts.focalY === 'number') ? opts.focalY : null;

      if (focusViewX === null || focusViewY === null) {
        let anchorRect = null;
        try {
          const sel = window.getSelection();
          if (sel && sel.rangeCount > 0 && page.contains(sel.getRangeAt(0).commonAncestorContainer)) {
            const rr = sel.getRangeAt(0).getBoundingClientRect();
            if (rr && (rr.height > 0 || rr.width > 0) && rr.bottom >= wrapRect.top && rr.top <= wrapRect.bottom) {
              anchorRect = rr;
            }
          }
        } catch (_) {}
        if (!anchorRect && isPptxDocument()) {
          const actSlide = page.querySelector('.pptx-slide-wrapper.active-slide') || page.querySelector('.pptx-slide-wrapper');
          if (actSlide) {
            const sr = actSlide.getBoundingClientRect();
            if (sr.bottom >= wrapRect.top && sr.top <= wrapRect.bottom) anchorRect = sr;
          }
        }
        if (anchorRect) {
          focusViewX = anchorRect.left + anchorRect.width / 2;
          focusViewY = anchorRect.top + anchorRect.height / 2;
        } else {
          focusViewX = wrapRect.left + wrapRect.width / 2;
          focusViewY = wrapRect.top + wrapRect.height * 0.4;
        }
      }

      const prevRect = page.getBoundingClientRect();
      const docX = prevScale > 0 ? (focusViewX - prevRect.left) / prevScale : 0;
      const docY = prevScale > 0 ? (focusViewY - prevRect.top) / prevScale : 0;

      page._dfZoomScale = scale;
      if (scale === 1) {
        page.style.transform = '';
        page.style.transformOrigin = '';
        page.style.marginBottom = '';
        page.style.marginRight = '';
      } else {
        const wrapW = edWrap ? edWrap.clientWidth : window.innerWidth;
        const baseW = page.offsetWidth || wrapW;
        const baseH = page.offsetHeight || 0;
        const overflowsX = (baseW * scale) > (wrapW - 16) || baseW > wrapW;
        page.style.transform = `scale(${scale})`;
        page.style.transformOrigin = overflowsX ? 'top left' : 'top center';
        page.style.marginBottom = baseH > 0 ? `${Math.round(baseH * (scale - 1))}px` : '';
        page.style.marginRight = overflowsX ? `${Math.max(wrapW - baseW, Math.round(baseW * (scale - 1)))}px` : '';
      }

      if (edWrap) {
        const nextRect = page.getBoundingClientRect();
        edWrap.scrollLeft = Math.max(0, edWrap.scrollLeft + ((nextRect.left + docX * scale) - focusViewX));
        edWrap.scrollTop = Math.max(0, edWrap.scrollTop + ((nextRect.top + docY * scale) - focusViewY));
      }
      if (!opts || !opts.quiet) {
        window.DocFlow?.ImageManager?.refreshElementListeners?.();
      }
    }

    const label = $('#editorZoomLabel');
    if (label) label.textContent = `${currentZoom}%`;
    if (!opts || !opts.quiet) {
      showToast(currentZoom === 100 ? 'Restored zoom to 100%' : `Zoom: ${currentZoom}%`, 'info');
    }
  }

  // Document-Only Mobile Pinch-to-Zoom & Ctrl+Wheel Focal Zoom for PDF, DOCX, HTML, MD, TXT, Excel & Previews
  function initMobilePinchZoom() {
    if (window._dfPinchZoomInit) return;
    window._dfPinchZoomInit = true;

    let pinchActive = false;
    let pinchKind = '';
    let startDist = 0;
    let startZoom = 100;
    let liveZoom = 100;
    let lastMidX = 0;
    let lastMidY = 0;
    let pdfAnchor = null;

    const getTouchDist = (t1, t2) => Math.hypot(t2.clientX - t1.clientX, t2.clientY - t1.clientY);
    const getTouchMid = (t1, t2) => ({ x: (t1.clientX + t2.clientX) / 2, y: (t1.clientY + t2.clientY) / 2 });

    const isInsideDocSurface = (el) => {
      if (!el || !el.closest) return '';
      const previewModal = $('#codePreviewModal');
      if (previewModal && previewModal.classList.contains('show') && el.closest('#mdPreviewRenderedArea')) {
        return 'preview';
      }
      if (el.closest('.topbar, .ribbon-container, .tab-bar, .statusbar, .read-mode-action-bar, .pdf-controls, .modal-overlay, .pptx-slide-sidebar')) {
        return '';
      }
      const mode = window.DocFlow?.currentMode;
      if (mode === 'view' && el.closest('#pdfWrap')) return 'pdf';
      if (document.body.classList.contains('docx-mode') && el.closest('#wordpageApp .workspace')) return 'docx';
      if (mode === 'edit' && el.closest('#editorWrap')) return 'editor';
      return '';
    };

    const getActivePdfZoom = () => window.DocFlow?.PDF?.getZoomPct?.() || 100;
    const getActiveDocxZoom = () => window.DocEditor?.getZoom?.() || currentZoom || 100;

    document.addEventListener('touchstart', (e) => {
      if (!e.touches || e.touches.length !== 2) return;
      const surface = isInsideDocSurface(e.target);
      if (!surface) return;
      e.preventDefault();
      pinchActive = true;
      window._dfPinchZooming = true;
      pinchKind = surface;
      startDist = Math.max(10, getTouchDist(e.touches[0], e.touches[1]));
      const mid = getTouchMid(e.touches[0], e.touches[1]);
      lastMidX = mid.x;
      lastMidY = mid.y;

      if (surface === 'pdf') {
        startZoom = getActivePdfZoom();
        const wrap = $('#pdfWrap');
        const pagesEl = $('#pdfPages');
        const wRect = wrap ? wrap.getBoundingClientRect() : { left: 0, top: 0 };
        let anchorPage = 1, relX = 0.5, relY = 0.5;
        if (pagesEl) {
          const cards = Array.from(pagesEl.querySelectorAll('.pdf-page-wrap'));
          const hit = cards.find(c => {
            const r = c.getBoundingClientRect();
            return mid.y >= r.top && mid.y <= r.bottom;
          }) || cards[0];
          if (hit) {
            const hr = hit.getBoundingClientRect();
            anchorPage = +hit.dataset.page || 1;
            relX = hr.width > 0 ? Math.max(0, Math.min(1, (mid.x - hr.left) / hr.width)) : 0.5;
            relY = hr.height > 0 ? Math.max(0, Math.min(1, (mid.y - hr.top) / hr.height)) : 0.5;
          }
        }
        pdfAnchor = {
          page: anchorPage,
          relX,
          relY,
          wrapLeft: wRect.left,
          wrapTop: wRect.top,
          contentX: wrap ? (wrap.scrollLeft + (mid.x - wRect.left)) : 0,
          contentY: wrap ? (wrap.scrollTop + (mid.y - wRect.top)) : 0
        };
      } else if (surface === 'docx') {
        startZoom = getActiveDocxZoom();
      } else {
        startZoom = currentZoom || 100;
      }
      liveZoom = startZoom;
    }, { capture: true, passive: false });

    document.addEventListener('touchmove', (e) => {
      if (!pinchActive || !e.touches || e.touches.length !== 2) return;
      e.preventDefault();
      e.stopPropagation();
      const curDist = Math.max(10, getTouchDist(e.touches[0], e.touches[1]));
      const mid = getTouchMid(e.touches[0], e.touches[1]);
      lastMidX = mid.x;
      lastMidY = mid.y;
      const ratio = curDist / startDist;

      if (pinchKind === 'pdf') {
        liveZoom = Math.min(400, Math.max(25, Math.round(startZoom * ratio)));
        const wrap = $('#pdfWrap');
        const pagesEl = $('#pdfPages');
        if (pagesEl) {
          const relScale = liveZoom / Math.max(1, startZoom);
          pagesEl.style.transformOrigin = '0 0';
          pagesEl.style.transform = `scale(${relScale})`;
          if (wrap && pdfAnchor) {
            wrap.scrollLeft = Math.max(0, pdfAnchor.contentX * relScale - (mid.x - pdfAnchor.wrapLeft));
            wrap.scrollTop = Math.max(0, pdfAnchor.contentY * relScale - (mid.y - pdfAnchor.wrapTop));
          }
        }
        const infoEl = $('#pdfZoomInfo');
        if (infoEl) infoEl.textContent = `${liveZoom}%`;
        const ribEl = $('#pdfRibbonZoomLabel');
        if (ribEl) ribEl.textContent = `${liveZoom}%`;
      } else {
        liveZoom = Math.min(300, Math.max(50, Math.round(startZoom * ratio)));
        setEditorZoom(liveZoom, { quiet: true, focalX: mid.x, focalY: mid.y });
      }
    }, { capture: true, passive: false });

    const finishPinch = (e) => {
      if (!pinchActive) return;
      if (e && e.touches && e.touches.length >= 2) return;
      pinchActive = false;
      window._dfPinchZooming = false;
      if (pinchKind === 'pdf') {
        const pagesEl = $('#pdfPages');
        if (pagesEl) {
          pagesEl.style.transform = '';
          pagesEl.style.transformOrigin = '';
        }
        if (Math.abs(liveZoom - startZoom) >= 2) {
          window.DocFlow?.PDF?.setPdfZoom?.(liveZoom, {
            quiet: true,
            focalPage: pdfAnchor?.page,
            focalRelX: pdfAnchor?.relX,
            focalRelY: pdfAnchor?.relY,
            focalViewX: lastMidX,
            focalViewY: lastMidY
          });
        } else {
          const infoEl = $('#pdfZoomInfo');
          if (infoEl) infoEl.textContent = `${getActivePdfZoom()}%`;
        }
      }
      pdfAnchor = null;
    };

    document.addEventListener('touchend', finishPinch, { capture: true, passive: true });
    document.addEventListener('touchcancel', finishPinch, { capture: true, passive: true });

    // Ctrl / Cmd + Wheel focal zoom across HTML, MD, TXT, Word, Excel & PDF
    document.addEventListener('wheel', (e) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      const surface = isInsideDocSurface(e.target);
      if (!surface) return;
      e.preventDefault();
      e.stopPropagation();
      const deltaStep = e.deltaY < 0 ? 10 : -10;
      if (surface === 'pdf') {
        window.DocFlow?.PDF?.setPdfZoom?.(getActivePdfZoom() + deltaStep, { quiet: true, focalX: e.clientX, focalY: e.clientY });
      } else if (surface === 'docx') {
        setEditorZoom(getActiveDocxZoom() + deltaStep, { quiet: true, focalX: e.clientX, focalY: e.clientY });
      } else {
        setEditorZoom(currentZoom + deltaStep, { quiet: true, focalX: e.clientX, focalY: e.clientY });
      }
    }, { capture: true, passive: false });

    // Guard against iOS/WebKit Safari outer viewport gesture zooming
    document.addEventListener('gesturestart', (e) => { e.preventDefault(); }, { passive: false });
    document.addEventListener('gesturechange', (e) => { e.preventDefault(); }, { passive: false });
  }

  // Document Statistics
  function showDocumentStats() {
    const isDocx = document.body.classList.contains('docx-mode');
    const editor = $('#editor');
    if (!editor && !isDocx) return;

    const flows = isDocx ? Array.from(document.querySelectorAll('#workspace .doc-flow')) : [editor];
    const text = isDocx
      ? (window.DocEditor?.getPlainText?.() || flows.map(f => f.innerText || '').join('\n'))
      : (editor.innerText || '');
    const words = text.trim() ? text.trim().split(/\s+/).filter(Boolean).length : 0;
    const charsWithSpaces = text.length;
    const charsWithoutSpaces = text.replace(/\s+/g, '').length;
    const paras = flows.reduce((n, r) => n + (r ? r.querySelectorAll('p, h1, h2, h3, h4, li').length : 0), 0) || (text.trim() ? 1 : 0);
    const readMins = words ? Math.max(1, Math.ceil(words / 200)) : 0;
    const speakMins = words ? Math.max(1, Math.ceil(words / 130)) : 0;

    const statsContent = $('#statsContent');
    if (statsContent) {
      statsContent.innerHTML = `
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:12px;margin-top:12px;">
          <div style="background:var(--bg-tertiary);padding:10px 14px;border-radius:8px;">
            <div style="font-size:11px;color:var(--text-muted);font-weight:600;">WORDS</div>
            <div style="font-size:20px;font-weight:700;color:var(--text-primary);margin-top:2px;">${words.toLocaleString()}</div>
          </div>
          <div style="background:var(--bg-tertiary);padding:10px 14px;border-radius:8px;">
            <div style="font-size:11px;color:var(--text-muted);font-weight:600;">PARAGRAPHS</div>
            <div style="font-size:20px;font-weight:700;color:var(--text-primary);margin-top:2px;">${paras.toLocaleString()}</div>
          </div>
          <div style="background:var(--bg-tertiary);padding:10px 14px;border-radius:8px;">
            <div style="font-size:11px;color:var(--text-muted);font-weight:600;">CHARACTERS</div>
            <div style="font-size:20px;font-weight:700;color:var(--text-primary);margin-top:2px;">${charsWithSpaces.toLocaleString()}</div>
          </div>
          <div style="background:var(--bg-tertiary);padding:10px 14px;border-radius:8px;">
            <div style="font-size:11px;color:var(--text-muted);font-weight:600;">NO SPACES</div>
            <div style="font-size:20px;font-weight:700;color:var(--text-primary);margin-top:2px;">${charsWithoutSpaces.toLocaleString()}</div>
          </div>
          <div style="background:var(--bg-tertiary);padding:10px 14px;border-radius:8px;">
            <div style="font-size:11px;color:var(--text-muted);font-weight:600;">READING TIME</div>
            <div style="font-size:20px;font-weight:700;color:var(--accent);margin-top:2px;">~${readMins} min</div>
          </div>
          <div style="background:var(--bg-tertiary);padding:10px 14px;border-radius:8px;">
            <div style="font-size:11px;color:var(--text-muted);font-weight:600;">SPEAKING TIME</div>
            <div style="font-size:20px;font-weight:700;color:var(--accent);margin-top:2px;">~${speakMins} min</div>
          </div>
        </div>
      `;
    }
    openModal('#statsModal');
  }

  // Comprehensive Categorized Symbols Map (Bug 4)
  const CATEGORIZED_SYMBOLS = {
    currency: [
      { s: '$', n: 'Dollar' }, { s: '€', n: 'Euro' }, { s: '£', n: 'Pound' }, { s: '¥', n: 'Yen' },
      { s: '₹', n: 'Rupee' }, { s: '₽', n: 'Ruble' }, { s: '₩', n: 'Won' }, { s: '₿', n: 'Bitcoin' },
      { s: '¢', n: 'Cent' }, { s: '¤', n: 'Currency' }, { s: '₸', n: 'Tenge' }, { s: '₺', n: 'Lira' },
      { s: '₫', n: 'Dong' }, { s: '₴', n: 'Hryvnia' }, { s: '฿', n: 'Baht' }, { s: '₲', n: 'Guarani' },
      { s: '₱', n: 'Peso' }, { s: '₵', n: 'Cedi' }, { s: 'Fr', n: 'Franc' }, { s: '₭', n: 'Kip' }
    ],
    math: [
      { s: '±', n: 'Plus-minus' }, { s: '×', n: 'Multiply' }, { s: '÷', n: 'Divide' }, { s: '=', n: 'Equals' },
      { s: '≠', n: 'Not equal' }, { s: '≈', n: 'Approximately' }, { s: '≤', n: 'Less or equal' }, { s: '≥', n: 'Greater or equal' },
      { s: '∑', n: 'Summation' }, { s: '∏', n: 'Product' }, { s: '√', n: 'Square root' }, { s: '∛', n: 'Cube root' },
      { s: '∞', n: 'Infinity' }, { s: '∫', n: 'Integral' }, { s: '∬', n: 'Double integral' }, { s: '∂', n: 'Partial diff' },
      { s: '∇', n: 'Nabla / Del' }, { s: '∈', n: 'Element of' }, { s: '∉', n: 'Not element of' }, { s: '⊂', n: 'Subset' },
      { s: '⊃', n: 'Superset' }, { s: '∪', n: 'Union' }, { s: '∩', n: 'Intersection' }, { s: '∧', n: 'Logical AND' },
      { s: '∨', n: 'Logical OR' }, { s: '¬', n: 'Negation' }, { s: '⊕', n: 'Circled plus' }, { s: '⊗', n: 'Circled times' },
      { s: '‰', n: 'Per mille' }, { s: '½', n: 'Half' }, { s: '¼', n: 'Quarter' }, { s: '¾', n: 'Three quarters' },
      { s: '⅓', n: 'One third' }, { s: '⅔', n: 'Two thirds' }, { s: '⅛', n: 'One eighth' }, { s: '⅜', n: 'Three eighths' }
    ],
    arrows: [
      { s: '←', n: 'Left arrow' }, { s: '↑', n: 'Up arrow' }, { s: '→', n: 'Right arrow' }, { s: '↓', n: 'Down arrow' },
      { s: '↔', n: 'Left right' }, { s: '↕', n: 'Up down' }, { s: '↖', n: 'North west' }, { s: '↗', n: 'North east' },
      { s: '↘', n: 'South east' }, { s: '↙', n: 'South west' }, { s: '⇐', n: 'Double left' }, { s: '⇒', n: 'Double right' },
      { s: '⇑', n: 'Double up' }, { s: '⇓', n: 'Double down' }, { s: '⇔', n: 'Double left right' }, { s: '➔', n: 'Heavy arrow' },
      { s: '➜', n: 'Thick arrow' }, { s: '➞', n: 'Triangle arrow' }, { s: '↺', n: 'Anticlockwise' }, { s: '↻', n: 'Clockwise' }
    ],
    typography: [
      { s: '§', n: 'Section' }, { s: '¶', n: 'Pilcrow / Paragraph' }, { s: '©', n: 'Copyright' }, { s: '®', n: 'Registered' },
      { s: '™', n: 'Trademark' }, { s: '•', n: 'Bullet' }, { s: '◦', n: 'White bullet' }, { s: '‣', n: 'Triangle bullet' },
      { s: '…', n: 'Ellipsis' }, { s: '–', n: 'En dash' }, { s: '—', n: 'Em dash' }, { s: '‘', n: 'Left single quote' },
      { s: '’', n: 'Right single quote' }, { s: '“', n: 'Left double quote' }, { s: '”', n: 'Right double quote' },
      { s: '«', n: 'Left guillemet' }, { s: '»', n: 'Right guillemet' }, { s: '‹', n: 'Single left guillemet' },
      { s: '›', n: 'Single right guillemet' }, { s: '¡', n: 'Inverted exclamation' }, { s: '¿', n: 'Inverted question' },
      { s: '№', n: 'Numero' }, { s: '°', n: 'Degree' }, { s: '℃', n: 'Celsius' }, { s: '℉', n: 'Fahrenheit' }
    ],
    greek: [
      { s: 'α', n: 'alpha' }, { s: 'β', n: 'beta' }, { s: 'γ', n: 'gamma' }, { s: 'δ', n: 'delta' },
      { s: 'ε', n: 'epsilon' }, { s: 'ζ', n: 'zeta' }, { s: 'η', n: 'eta' }, { s: 'θ', n: 'theta' },
      { s: 'ι', n: 'iota' }, { s: 'κ', n: 'kappa' }, { s: 'λ', n: 'lambda' }, { s: 'μ', n: 'mu' },
      { s: 'ν', n: 'nu' }, { s: 'ξ', n: 'xi' }, { s: 'ο', n: 'omicron' }, { s: 'π', n: 'pi' },
      { s: 'ρ', n: 'rho' }, { s: 'σ', n: 'sigma' }, { s: 'τ', n: 'tau' }, { s: 'υ', n: 'upsilon' },
      { s: 'φ', n: 'phi' }, { s: 'χ', n: 'chi' }, { s: 'ψ', n: 'psi' }, { s: 'ω', n: 'omega' },
      { s: 'Γ', n: 'Gamma' }, { s: 'Δ', n: 'Delta' }, { s: 'Θ', n: 'Theta' }, { s: 'Λ', n: 'Lambda' },
      { s: 'Ξ', n: 'Xi' }, { s: 'Π', n: 'Pi' }, { s: 'Σ', n: 'Sigma' }, { s: 'Φ', n: 'Phi' },
      { s: 'Ψ', n: 'Psi' }, { s: 'Ω', n: 'Omega' }
    ],
    shapes: [
      { s: '★', n: 'Black star' }, { s: '☆', n: 'White star' }, { s: '♠', n: 'Spade' }, { s: '♣', n: 'Club' },
      { s: '♥', n: 'Heart' }, { s: '♦', n: 'Diamond' }, { s: '✦', n: 'Four point star' }, { s: '✧', n: 'Sparkle' },
      { s: '✪', n: 'Circled star' }, { s: '✓', n: 'Check' }, { s: '✔', n: 'Heavy check' }, { s: '✕', n: 'Cross' },
      { s: '✖', n: 'Heavy cross' }, { s: '✗', n: 'Ballot cross' }, { s: '✎', n: 'Pencil' }, { s: '✉', n: 'Envelope' },
      { s: '☎', n: 'Phone' }, { s: '✂', n: 'Scissors' }, { s: '✈', n: 'Airplane' }, { s: '☕', n: 'Coffee' },
      { s: '⚡', n: 'Lightning' }, { s: '❄', n: 'Snowflake' }, { s: '☀', n: 'Sun' }, { s: '☁', n: 'Cloud' },
      { s: '◼', n: 'Black square' }, { s: '◻', n: 'White square' }, { s: '▲', n: 'Up triangle' }, { s: '▼', n: 'Down triangle' },
      { s: '◆', n: 'Black diamond' }, { s: '◈', n: 'White diamond' }, { s: '◉', n: 'Fisheye' }, { s: '◌', n: 'Dotted circle' }
    ]
  };

  function initSymbolsModal() {
    const grid = $('#symbolsGrid');
    const searchInput = $('#symbolSearchInput');
    const tabs = $$('.symbol-cat-tab');
    if (!grid) return;

    let currentCategory = 'all';

    function renderSymbols(filter = '') {
      grid.innerHTML = '';
      const query = filter.toLowerCase().trim();

      let symbolList = [];
      if (currentCategory === 'all') {
        Object.values(CATEGORIZED_SYMBOLS).forEach(arr => symbolList.push(...arr));
      } else if (CATEGORIZED_SYMBOLS[currentCategory]) {
        symbolList = CATEGORIZED_SYMBOLS[currentCategory];
      }

      if (query) {
        symbolList = symbolList.filter(item => item.s.includes(query) || item.n.toLowerCase().includes(query));
      }

      if (!symbolList.length) {
        grid.innerHTML = `<div style="grid-column:1/-1;text-align:center;padding:20px;color:var(--text-muted);font-size:12px;">No matching symbols found</div>`;
        return;
      }

      symbolList.forEach(item => {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'symbol-cell';
        btn.textContent = item.s;
        btn.title = `${item.n} (${item.s})`;
        btn.addEventListener('click', () => {
          if (window.DocFlow.Editor) {
            window.DocFlow.Editor.insertHtmlAtCursor(item.s);
            showToast(`Inserted symbol ${item.s}`, 'info');
          }
          closeModal('#symbolModal');
        });
        grid.appendChild(btn);
      });
    }

    tabs.forEach(tab => {
      tab.addEventListener('click', () => {
        tabs.forEach(t => t.classList.remove('active'));
        tab.classList.add('active');
        currentCategory = tab.dataset.cat || 'all';
        renderSymbols(searchInput ? searchInput.value : '');
      });
    });

    searchInput?.addEventListener('input', e => {
      renderSymbols(e.target.value);
    });

    renderSymbols();

    $('#symbolCancel')?.addEventListener('click', () => closeModal('#symbolModal'));
    $('#statsCloseBtn')?.addEventListener('click', () => closeModal('#statsModal'));
  }

  // Custom Page Border Modal (Issue 2)
  function initCustomBorderModal() {
    const modal = $('#customPageBorderModal');
    if (!modal) return;

    const closeBtn = $('#customPageBorderCloseBtn');
    const cancelBtn = $('#customBorderCancelBtn');
    const applyBtn = $('#customBorderApplyBtn');
    const removeBtn = $('#customBorderRemoveBtn');

    const lineTypeSelect = $('#customBorderLineType');
    const widthSelect = $('#customBorderWidth');
    const colorInput = $('#customBorderColorInput');
    const colorText = $('#customBorderColorText');
    const radiusSelect = $('#customBorderRadius');
    const previewBox = $('#customBorderPreviewBox');

    function updatePreview() {
      const lineType = lineTypeSelect?.value || 'solid';
      const width = widthSelect?.value || '2px';
      const color = colorInput?.value || '#0284c7';
      const radius = radiusSelect?.value || '0px';
      if (previewBox) {
        previewBox.style.borderRadius = radius;
        if (lineType === 'wavy') {
          previewBox.style.border = `${width} double ${color}`;
          previewBox.style.boxShadow = '';
          previewBox.style.outline = `1.5px dashed ${color}`;
          previewBox.style.outlineOffset = '2px';
        } else if (lineType === 'glow') {
          previewBox.style.border = `${width} solid ${color}`;
          previewBox.style.boxShadow = `0 0 12px ${color}`;
          previewBox.style.outline = '';
        } else {
          previewBox.style.border = `${width} ${lineType} ${color}`;
          previewBox.style.boxShadow = '';
          previewBox.style.outline = '';
        }
      }
    }

    closeBtn?.addEventListener('click', () => closeModal('#customPageBorderModal'));
    cancelBtn?.addEventListener('click', () => closeModal('#customPageBorderModal'));

    colorInput?.addEventListener('input', e => {
      if (colorText) colorText.value = e.target.value;
      updatePreview();
    });

    colorText?.addEventListener('input', e => {
      const val = e.target.value.trim();
      if (/^#[0-9a-fA-F]{3,8}$/.test(val) && colorInput) {
        colorInput.value = val;
      }
      updatePreview();
    });

    lineTypeSelect?.addEventListener('change', updatePreview);
    widthSelect?.addEventListener('change', updatePreview);
    radiusSelect?.addEventListener('change', updatePreview);

    applyBtn?.addEventListener('click', () => {
      const lineType = lineTypeSelect?.value || 'solid';
      const width = widthSelect?.value || '2px';
      const color = colorInput?.value || '#0284c7';
      const radius = radiusSelect?.value || '0px';
      const borderCfg = { style: lineType, width, color, radius };
      if (document.body.classList.contains('docx-mode') && window.DocEditor?.setPageBorder) {
        window.DocEditor.setPageBorder({
          style: lineType === 'wavy' ? 'double' : (lineType === 'glow' ? 'solid' : lineType),
          width,
          color,
          radius
        });
        window.DocFlow.Editor?.notifyChange();
        updateLayoutSetting('pageBorder', borderCfg);
        showToast(`Custom border (${width} ${lineType}) applied`, 'success');
        closeModal('#customPageBorderModal');
        return;
      }
      const page = $('.editor-page');
      if (page) {
        window.DocFlow.Editor?.saveSnapshot?.();

        page.classList.remove('page-border-box', 'page-border-shadow', 'page-border-double', 'page-border-wavy', 'page-border-glow');
        if (lineType === 'wavy') {
          page.style.border = `${width} double ${color}`;
          page.style.boxShadow = '';
          page.style.outline = `1.5px dashed ${color}`;
          page.style.outlineOffset = '2px';
          page.classList.add('page-border-wavy');
        } else if (lineType === 'glow') {
          page.style.border = `${width} solid ${color}`;
          page.style.boxShadow = `0 0 14px ${color}`;
          page.style.outline = '';
          page.classList.add('page-border-glow');
        } else {
          page.style.border = `${width} ${lineType} ${color}`;
          page.style.boxShadow = '';
          page.style.outline = '';
        }
        page.style.borderRadius = radius;

        window.DocFlow.Editor?.notifyChange();
        updateLayoutSetting('pageBorder', borderCfg);
        showToast(`Custom border (${width} ${lineType}) applied`, 'success');
      }
      closeModal('#customPageBorderModal');
    });

    removeBtn?.addEventListener('click', () => {
      if (document.body.classList.contains('docx-mode') && window.DocEditor?.setPageBorder) {
        window.DocEditor.setPageBorder('none');
        window.DocFlow.Editor?.notifyChange();
        updateLayoutSetting('pageBorder', 'none');
        showToast('Page border removed', 'info');
        closeModal('#customPageBorderModal');
        return;
      }
      const page = $('.editor-page');
      if (page) {
        window.DocFlow.Editor?.saveSnapshot?.();
        page.style.border = '';
        page.style.borderRadius = '';
        page.style.boxShadow = '';
        page.style.outline = '';
        page.classList.remove('page-border-box', 'page-border-shadow', 'page-border-double', 'page-border-wavy', 'page-border-glow');
        window.DocFlow.Editor?.notifyChange();
        updateLayoutSetting('pageBorder', 'none');
        showToast('Page border removed', 'info');
      }
      closeModal('#customPageBorderModal');
    });

    updatePreview();
  }

  // Whiteboard & Excalidraw Canvas Studio (Insert Tab -> Draw Tool)
  function initPaintModal() {
    const paintBtn = $('#openPaintModalBtn') || $('#ribbonInsertPaintBtn');
    const canvas = $('#paintCanvas');
    if (!canvas) return;

    const ctx = canvas.getContext('2d');
    const colorInput = $('#paintColor');
    const fillInput = $('#paintFillColor');
    const transFillCheckbox = $('#paintTransparentFill');
    const brushInput = $('#paintBrushSize');
    const undoBtn = $('#paintUndoBtn');
    const clearBtn = $('#paintClearBtn');
    const cancelBtn = $('#paintCancel');
    const footerCancelBtn = $('#paintFooterCancel');
    const insertBtn = $('#paintInsertBtn');

    const tabExcalidraw = $('#tabExcalidrawStudio');
    const tabCanvas = $('#tabQuickCanvas');
    const excalidrawWrapper = $('#excalidrawWrapper');
    const quickCanvasWrapper = $('#quickCanvasWrapper');

    let excalidrawMounted = false;
    let excalidrawAPI = null;

    function mountExcalidraw() {
      const container = document.getElementById('excalidrawContainer');
      if (!container) return;
      if (window.ExcalidrawLib && window.React && window.ReactDOM) {
        if (!excalidrawMounted) {
          excalidrawMounted = true;
          const loadingEl = document.getElementById('excalidrawLoading');
          if (loadingEl) loadingEl.style.display = 'none';

          try {
            const root = window.ReactDOM.createRoot(container);
            root.render(
              window.React.createElement(window.ExcalidrawLib.Excalidraw, {
                excalidrawAPI: (api) => {
                  excalidrawAPI = api;
                  window.currentExcalidrawAPI = api;
                },
                initialData: {
                  appState: { viewBackgroundColor: '#ffffff' }
                }
              })
            );
          } catch (err) {
            console.warn('Excalidraw mount fallback:', err);
            if (loadingEl) loadingEl.textContent = 'Excalidraw loaded in Quick Canvas mode';
          }
        }
      } else {
        const loadingEl = document.getElementById('excalidrawLoading');
        if (loadingEl) {
          loadingEl.innerHTML = '<span style="color:var(--text-secondary);"><i class="fas fa-info-circle"></i> Excalidraw online engine connecting. Switch to Quick Canvas to sketch immediately.</span>';
        }
      }
    }

    tabExcalidraw?.addEventListener('click', () => {
      tabExcalidraw.classList.add('active');
      tabCanvas?.classList.remove('active');
      if (excalidrawWrapper) excalidrawWrapper.style.display = 'block';
      if (quickCanvasWrapper) quickCanvasWrapper.style.display = 'none';
      mountExcalidraw();
    });

    tabCanvas?.addEventListener('click', () => {
      tabCanvas.classList.add('active');
      tabExcalidraw?.classList.remove('active');
      if (excalidrawWrapper) excalidrawWrapper.style.display = 'none';
      if (quickCanvasWrapper) quickCanvasWrapper.style.display = 'flex';
    });

    paintBtn?.addEventListener('click', () => {
      if (window.DocFlow.currentMode !== 'edit') {
        showToast('Open a document in edit mode first', 'info');
        return;
      }
      openModal('#paintModal');
      setTimeout(mountExcalidraw, 100);
    });

    cancelBtn?.addEventListener('click', () => closeModal('#paintModal'));
    footerCancelBtn?.addEventListener('click', () => closeModal('#paintModal'));

    let activeTool = 'pen';
    let isDrawing = false;
    let startX = 0, startY = 0;
    let snapshot = null;
    let undoStack = [];

    const saveUndo = () => {
      if (undoStack.length > 25) undoStack.shift();
      undoStack.push(ctx.getImageData(0, 0, canvas.width, canvas.height));
    };

    const resetCanvas = () => {
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      undoStack = [];
      saveUndo();
    };
    resetCanvas();

    // Tool switcher buttons
    $$('#paintModal .draw-tool-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        $$('#paintModal .draw-tool-btn').forEach(b => b.classList.remove('active'));
        btn.classList.add('active');
        activeTool = btn.dataset.tool || 'pen';
        showToast(`Tool: ${activeTool.toUpperCase()}`, 'info');
      });
    });

    undoBtn?.addEventListener('click', () => {
      if (undoStack.length > 1) {
        undoStack.pop(); // Remove current state
        const prev = undoStack[undoStack.length - 1];
        ctx.putImageData(prev, 0, 0);
        showToast('Undo performed', 'info');
      } else {
        showToast('Nothing to undo', 'info');
      }
    });

    clearBtn?.addEventListener('click', () => {
      resetCanvas();
      showToast('Canvas cleared', 'info');
    });

    cancelBtn?.addEventListener('click', () => closeModal('#paintModal'));

    paintBtn?.addEventListener('click', () => {
      if (window.DocFlow.currentMode !== 'edit') {
        showToast('Open a document in edit mode first', 'info');
        return;
      }
      openModal('#paintModal');
    });

    const getPos = e => {
      const rect = canvas.getBoundingClientRect();
      const clientX = e.clientX !== undefined ? e.clientX : (e.touches && e.touches[0] ? e.touches[0].clientX : 0);
      const clientY = e.clientY !== undefined ? e.clientY : (e.touches && e.touches[0] ? e.touches[0].clientY : 0);
      const scaleX = canvas.width / rect.width;
      const scaleY = canvas.height / rect.height;
      return {
        x: (clientX - rect.left) * scaleX,
        y: (clientY - rect.top) * scaleY
      };
    };

    const drawArrow = (fromX, fromY, toX, toY, width, color) => {
      ctx.beginPath();
      ctx.moveTo(fromX, fromY);
      ctx.lineTo(toX, toY);
      ctx.strokeStyle = color;
      ctx.lineWidth = width;
      ctx.stroke();

      const angle = Math.atan2(toY - fromY, toX - fromX);
      const headLen = Math.max(12, width * 3);
      ctx.beginPath();
      ctx.moveTo(toX, toY);
      ctx.lineTo(toX - headLen * Math.cos(angle - Math.PI / 6), toY - headLen * Math.sin(angle - Math.PI / 6));
      ctx.lineTo(toX - headLen * Math.cos(angle + Math.PI / 6), toY - headLen * Math.sin(angle + Math.PI / 6));
      ctx.closePath();
      ctx.fillStyle = color;
      ctx.fill();
    };

    const startDraw = e => {
      isDrawing = true;
      const pos = getPos(e);
      startX = pos.x;
      startY = pos.y;
      snapshot = ctx.getImageData(0, 0, canvas.width, canvas.height);

      if (activeTool === 'pen' || activeTool === 'eraser') {
        ctx.beginPath();
        ctx.moveTo(startX, startY);
      }
    };

    const draw = e => {
      if (!isDrawing) return;
      const pos = getPos(e);
      const strokeColor = colorInput ? colorInput.value : '#1e293b';
      const fillColor = fillInput ? fillInput.value : '#fef08a';
      const isTransparent = transFillCheckbox ? transFillCheckbox.checked : true;
      const width = parseInt(brushInput?.value, 10) || 3;

      if (activeTool === 'pen') {
        ctx.strokeStyle = strokeColor;
        ctx.lineWidth = width;
        ctx.lineCap = 'round';
        ctx.lineJoin = 'round';
        ctx.lineTo(pos.x, pos.y);
        ctx.stroke();
      } else if (activeTool === 'eraser') {
        ctx.strokeStyle = '#ffffff';
        ctx.lineWidth = width * 3;
        ctx.lineCap = 'round';
        ctx.lineJoin = 'round';
        ctx.lineTo(pos.x, pos.y);
        ctx.stroke();
      } else {
        // Shapes preview: restore canvas before drawing live preview
        ctx.putImageData(snapshot, 0, 0);
        ctx.strokeStyle = strokeColor;
        ctx.fillStyle = fillColor;
        ctx.lineWidth = width;
        ctx.lineCap = 'round';
        ctx.lineJoin = 'round';

        if (activeTool === 'line') {
          ctx.beginPath();
          ctx.moveTo(startX, startY);
          ctx.lineTo(pos.x, pos.y);
          ctx.stroke();
        } else if (activeTool === 'arrow') {
          drawArrow(startX, startY, pos.x, pos.y, width, strokeColor);
        } else if (activeTool === 'rect') {
          const w = pos.x - startX;
          const h = pos.y - startY;
          if (!isTransparent) ctx.fillRect(startX, startY, w, h);
          ctx.strokeRect(startX, startY, w, h);
        } else if (activeTool === 'diamond') {
          const midX = (startX + pos.x) / 2;
          const midY = (startY + pos.y) / 2;
          ctx.beginPath();
          ctx.moveTo(midX, startY);
          ctx.lineTo(pos.x, midY);
          ctx.lineTo(midX, pos.y);
          ctx.lineTo(startX, midY);
          ctx.closePath();
          if (!isTransparent) ctx.fill();
          ctx.stroke();
        } else if (activeTool === 'ellipse') {
          const rx = Math.abs(pos.x - startX) / 2;
          const ry = Math.abs(pos.y - startY) / 2;
          const cx = (startX + pos.x) / 2;
          const cy = (startY + pos.y) / 2;
          ctx.beginPath();
          ctx.ellipse(cx, cy, Math.max(1, rx), Math.max(1, ry), 0, 0, Math.PI * 2);
          if (!isTransparent) ctx.fill();
          ctx.stroke();
        }
      }
    };

    const stopDraw = () => {
      if (!isDrawing) return;
      isDrawing = false;
      const strokeColor = colorInput ? colorInput.value : '#1e293b';

      if (activeTool === 'text') {
        window.DocFlow.UI?.showPromptModal?.({
          title: 'Canvas Text Label',
          message: 'Enter text for label:',
          placeholder: 'Label text...',
          confirmText: 'Insert Text',
          onConfirm: (text) => {
            if (text && text.trim()) {
              ctx.font = 'bold 16px Inter, sans-serif';
              ctx.fillStyle = strokeColor;
              ctx.fillText(text.trim(), startX, startY);
              saveUndo();
            }
          }
        });
      } else if (activeTool === 'note') {
        window.DocFlow.UI?.showPromptModal?.({
          title: 'Sticky Note',
          message: 'Enter sticky note text:',
          placeholder: 'Sticky note content...',
          confirmText: 'Insert Note',
          onConfirm: (note) => {
            if (note && note.trim()) {
              const nw = 140, nh = 90;
              ctx.fillStyle = '#fef08a';
              ctx.strokeStyle = '#eab308';
              ctx.lineWidth = 1.5;
              ctx.fillRect(startX, startY, nw, nh);
              ctx.strokeRect(startX, startY, nw, nh);
              ctx.font = '13px Inter, sans-serif';
              ctx.fillStyle = '#1c1917';
              ctx.fillText(note.trim().slice(0, 30), startX + 10, startY + 28);
              if (note.trim().length > 30) {
                ctx.fillText(note.trim().slice(30, 60), startX + 10, startY + 48);
              }
              saveUndo();
            }
          }
        });
      }
      saveUndo();
    };

    canvas.addEventListener('mousedown', startDraw);
    canvas.addEventListener('mousemove', draw);
    window.addEventListener('mouseup', stopDraw);

    canvas.addEventListener('touchstart', e => { e.preventDefault(); startDraw(e); }, { passive: false });
    canvas.addEventListener('touchmove', e => { e.preventDefault(); draw(e); }, { passive: false });
    window.addEventListener('touchend', stopDraw);

    insertBtn?.addEventListener('click', async () => {
      // If Excalidraw Studio tab is active, export from official Excalidraw API
      if (tabExcalidraw?.classList.contains('active') && excalidrawAPI && window.ExcalidrawLib) {
        try {
          const elements = excalidrawAPI.getSceneElements();
          const files = excalidrawAPI.getFiles();
          if (elements && elements.length > 0) {
            const canvasEl = await window.ExcalidrawLib.exportToCanvas({
              elements,
              files,
              appState: { exportWithDarkMode: false, exportBackground: true }
            });
            const dataUrl = canvasEl.toDataURL('image/png');
            closeModal('#paintModal');
            if (window.DocFlow.ImageManager?.insertImageIntoDocument) {
              window.DocFlow.ImageManager.insertImageIntoDocument(dataUrl, 'Excalidraw Whiteboard');
            } else {
              window.DocFlow.Editor?.insertHtmlAtCursor(`<img src="${dataUrl}" alt="Excalidraw Whiteboard" data-wrap="inline" style="max-width:100%;height:auto;"><p><br></p>`);
            }
            showToast('Excalidraw whiteboard diagram inserted into document', 'success');
            return;
          }
        } catch (err) {
          console.warn('Excalidraw export fallback to canvas:', err);
        }
      }

      // Quick Canvas export
      closeModal('#paintModal');
      const dataUrl = canvas.toDataURL('image/png');
      if (window.DocFlow.ImageManager?.insertImageIntoDocument) {
        window.DocFlow.ImageManager.insertImageIntoDocument(dataUrl, 'Excalidraw Diagram');
      } else {
        window.DocFlow.Editor?.insertHtmlAtCursor(`<img src="${dataUrl}" alt="Excalidraw Diagram" data-wrap="inline" style="max-width:100%;height:auto;"><p><br></p>`);
      }
      showToast('Whiteboard diagram inserted into document', 'success');
    });
  }

  // Animated GIF Search and Insertion Modal (Enhanced Responsive Search & Direct URL)
  function initGifModal() {
    const gifBtn = $('#ribbonInsertGifBtn');
    const gifModal = $('#gifModal');
    const searchInput = $('#gifSearchInput');
    const clearSearchBtn = $('#gifClearSearchBtn');
    const searchBtn = $('#gifSearchBtn');
    const gifGrid = $('#gifGrid');
    const closeBtn = $('#gifModalClose');
    const cancelBtn = $('#gifCancel');

    const tabBrowse = $('#gifTabBrowse');
    const tabUrl = $('#gifTabUrl');
    const searchBarSection = $('#gifSearchBarSection');
    const tagChipsSection = $('#gifTagChips');
    const urlSection = $('#gifUrlSection');
    const directUrlInput = $('#gifDirectUrlInput');
    const directUrlPreview = $('#gifUrlPreview');
    const insertDirectBtn = $('#gifInsertDirectBtn');

    if (!gifModal || !gifGrid) return;

    // Comprehensive Curated Library of animated GIFs
    const CURATED_GIFS = [
      // Trending
      { url: 'https://media.giphy.com/media/26AHONQ79FdWZhAI0/giphy.gif', title: 'Thumbs Up', tags: ['trending', 'thumbs up', 'good', 'yes', 'ok'] },
      { url: 'https://media.giphy.com/media/artj92V8o75VPL7AeQ/giphy.gif', title: 'Clapping Hands', tags: ['trending', 'congratulations', 'clap', 'applause', 'bravo'] },
      { url: 'https://media.giphy.com/media/111ebonMs90YLu/giphy.gif', title: 'Great Job', tags: ['trending', 'thumbs up', 'approve', 'congrats'] },
      { url: 'https://media.giphy.com/media/d20PG6M63A3dVd2U/giphy.gif', title: 'Excited Yay', tags: ['trending', 'celebration', 'happy', 'yay', 'excited'] },
      { url: 'https://media.giphy.com/media/l0MYt5jPR6QX5pnqM/giphy.gif', title: 'Confetti Party', tags: ['trending', 'celebration', 'party', 'confetti'] },
      { url: 'https://media.giphy.com/media/3o7TKMt1VVNkHV2PaE/giphy.gif', title: 'Thinking Pose', tags: ['trending', 'thinking', 'hmm', 'smart', 'idea'] },

      // Cats
      { url: 'https://media.giphy.com/media/JIX9t2j0ZTN9S/giphy.gif', title: 'Cat Typing Fast', tags: ['cat', 'cats', 'work', 'typing', 'coding', 'computer'] },
      { url: 'https://media.giphy.com/media/MDJ9IbxxvDUQM/giphy.gif', title: 'Cute Cat Wave', tags: ['cat', 'cats', 'welcome', 'cute', 'hello', 'wave'] },
      { url: 'https://media.giphy.com/media/BzyTuYCmvSORqs1ABM/giphy.gif', title: 'Cat High Five', tags: ['cat', 'cats', 'thumbs up', 'high five', 'cool', 'yes'] },
      { url: 'https://media.giphy.com/media/mlvseq9yvZhba/giphy.gif', title: 'Cat Party', tags: ['cat', 'cats', 'celebration', 'dance', 'party'] },
      { url: 'https://media.giphy.com/media/vFKqnCdLPNOKc/giphy.gif', title: 'Sleepy Cat', tags: ['cat', 'cats', 'tired', 'sleep', 'rest'] },

      // Dogs
      { url: 'https://media.giphy.com/media/mCRJDo24UvJMA/giphy.gif', title: 'Happy Dog Tail', tags: ['dog', 'dogs', 'happy', 'cute', 'excited'] },
      { url: 'https://media.giphy.com/media/bbshzgyFQDqPHXBo4c/giphy.gif', title: 'Dog Typing', tags: ['dog', 'dogs', 'work', 'typing', 'computer'] },
      { url: 'https://media.giphy.com/media/4Zo41lhzKt6iZ8xff9/giphy.gif', title: 'Dog Smiling', tags: ['dog', 'dogs', 'happy', 'smile', 'thumbs up'] },

      // Celebration & Congrats
      { url: 'https://media.giphy.com/media/Is1O1TWV0LEJi/giphy.gif', title: 'Celebration Dance', tags: ['celebration', 'party', 'dance', 'fun', 'happy'] },
      { url: 'https://media.giphy.com/media/g9582DNuQppxC/giphy.gif', title: 'Cheers Toast', tags: ['celebration', 'congratulations', 'cheers', 'drink'] },
      { url: 'https://media.giphy.com/media/3oz8xAFtqoOUUrsh7W/giphy.gif', title: 'Standing Ovation', tags: ['congratulations', 'applause', 'clap', 'bravo'] },
      { url: 'https://media.giphy.com/media/5GoVLqeAOo6PK/giphy.gif', title: 'Super Excited', tags: ['celebration', 'excited', 'yay', 'happy'] },

      // Thumbs Up & Yes
      { url: 'https://media.giphy.com/media/10UeedrT5MIfPG/giphy.gif', title: 'Nodding Yes', tags: ['thumbs up', 'yes', 'agree', 'nod'] },
      { url: 'https://media.giphy.com/media/NEvPzZ8bdvtxG/giphy.gif', title: 'Approval Nod', tags: ['thumbs up', 'yes', 'approve', 'agree'] },
      { url: 'https://media.giphy.com/media/diUKszNTUghVe/giphy.gif', title: 'Double Thumbs Up', tags: ['thumbs up', 'yes', 'great', 'awesome'] },

      // Work & Coffee
      { url: 'https://media.giphy.com/media/unQ3IJU2RG7DO/giphy.gif', title: 'Typing Hard', tags: ['work', 'typing', 'busy', 'computer', 'coding'] },
      { url: 'https://media.giphy.com/media/o0vwzuFwCGAFO/giphy.gif', title: 'Coffee Sip', tags: ['coffee', 'work', 'morning', 'drink'] },
      { url: 'https://media.giphy.com/media/3oKIPnAiaMCws8nOsE/giphy.gif', title: 'Need Coffee', tags: ['coffee', 'morning', 'energy', 'work'] },

      // Dance & Fun
      { url: 'https://media.giphy.com/media/blSTtZehjAZ8I/giphy.gif', title: 'Happy Dance', tags: ['dance', 'fun', 'happy', 'music'] },
      { url: 'https://media.giphy.com/media/DhstvI3zZ598A/giphy.gif', title: 'Groovy Moves', tags: ['dance', 'party', 'music', 'fun'] },
      { url: 'https://media.giphy.com/media/3ohzdIuqJoo8QdKlnW/giphy.gif', title: 'Dancing Celebration', tags: ['dance', 'party', 'fun'] },

      // Thinking & Smart
      { url: 'https://media.giphy.com/media/d3mlE7uhX8KFgEmY/giphy.gif', title: 'Smart Thinking', tags: ['thinking', 'smart', 'idea', 'brain'] },
      { url: 'https://media.giphy.com/media/a5viI92PAF89q/giphy.gif', title: 'Pondering Idea', tags: ['thinking', 'hmm', 'question', 'idea'] },

      // Welcome & Thank You
      { url: 'https://media.giphy.com/media/dzaUX7CAG0Ihi/giphy.gif', title: 'Welcome Wave', tags: ['welcome', 'hello', 'hi', 'wave'] },
      { url: 'https://media.giphy.com/media/ASd0Ukj0y3qMM/giphy.gif', title: 'Friendly Wave', tags: ['welcome', 'hello', 'wave'] },
      { url: 'https://media.giphy.com/media/osAcIGJnYE0VU76L63/giphy.gif', title: 'Thank You Bow', tags: ['thank you', 'thanks', 'gratitude'] },
      { url: 'https://media.giphy.com/media/3oz8xIsloV7zOmt81G/giphy.gif', title: 'Many Thanks', tags: ['thank you', 'thanks', 'grateful'] },

      // Loading
      { url: 'https://media.giphy.com/media/3oEjI6SIIHBdRxXI40/giphy.gif', title: 'Loading Spinner', tags: ['loading', 'wait', 'spinner', 'progress'] }
    ];

    function renderGifs(list) {
      gifGrid.innerHTML = '';
      if (!list || !list.length) {
        gifGrid.innerHTML = `
          <div style="grid-column:1/-1;text-align:center;padding:28px 16px;color:var(--text-muted);font-size:12.5px;">
            <i class="fas fa-magnifying-glass" style="font-size:24px;margin-bottom:8px;opacity:0.5;display:block;"></i>
            No animated GIFs found. Try searching keywords like <strong>cat, thumbs up, celebration, work, dance</strong>, or paste a GIF URL above.
          </div>`;
        return;
      }
      list.forEach(item => {
        const card = document.createElement('div');
        card.className = 'gif-card';
        card.style.cssText = 'cursor:pointer;border-radius:6px;overflow:hidden;background:#000;display:flex;align-items:center;justify-content:center;height:105px;border:1px solid var(--border);transition:transform 0.15s ease, box-shadow 0.15s ease;position:relative;';
        card.title = item.title || 'Click to insert';
        card.innerHTML = `<img src="${item.url}" alt="${escHtml(item.title || 'GIF')}" style="width:100%;height:100%;object-fit:cover;" loading="lazy">`;

        card.addEventListener('mouseenter', () => {
          card.style.transform = 'scale(1.03)';
          card.style.boxShadow = '0 6px 12px rgba(0,0,0,0.3)';
        });
        card.addEventListener('mouseleave', () => {
          card.style.transform = 'scale(1)';
          card.style.boxShadow = 'none';
        });

        card.addEventListener('click', () => {
          closeModal('#gifModal');
          if (window.DocFlow.ImageManager?.insertImageIntoDocument) {
            window.DocFlow.ImageManager.insertImageIntoDocument(item.url, item.title || 'Animated GIF');
          } else {
            window.DocFlow.Editor?.insertHtmlAtCursor(`<img src="${item.url}" alt="${escHtml(item.title)}" data-wrap="inline" style="max-width:100%;margin:4px 8px 4px 0;display:inline-block;vertical-align:middle;">&nbsp;`);
          }
          showToast('Animated GIF inserted into document', 'success');
        });
        gifGrid.appendChild(card);
      });
    }

    function searchCuratedGifs(query) {
      const q = query.toLowerCase().trim();
      if (!q || q === 'trending') return CURATED_GIFS;

      return CURATED_GIFS.filter(item => {
        if (item.title.toLowerCase().includes(q)) return true;
        return item.tags.some(t => t.includes(q) || q.includes(t));
      });
    }

    async function searchNetworkGifs(query) {
      const q = query.trim();
      gifGrid.innerHTML = `
        <div style="grid-column:1/-1;text-align:center;padding:28px 16px;color:var(--text-muted);font-size:12.5px;">
          <i class="fas fa-spinner fa-spin" style="margin-right:6px;color:var(--accent);"></i> Searching GIFs for "${escHtml(q)}"...
        </div>`;

      const curatedMatches = searchCuratedGifs(q);

      try {
        const controller = new AbortController();
        const timeoutId = setTimeout(() => controller.abort(), 2000);
        const res = await fetch(`https://api.giphy.com/v1/gifs/search?api_key=dc6zaTOxFJmzC&q=${encodeURIComponent(q)}&limit=16`, { signal: controller.signal });
        clearTimeout(timeoutId);
        if (res.ok) {
          const data = await res.json();
          if (data && data.data && data.data.length) {
            const results = data.data.map(g => ({
              url: g.images.fixed_height.url || g.images.original.url,
              title: g.title || q
            }));
            renderGifs(results);
            return;
          }
        }
      } catch (e) { }

      renderGifs(curatedMatches.length ? curatedMatches : CURATED_GIFS.slice(0, 8));
    }

    tabBrowse?.addEventListener('click', () => {
      tabBrowse.classList.add('active');
      tabUrl?.classList.remove('active');
      if (searchBarSection) searchBarSection.style.display = 'flex';
      if (tagChipsSection) tagChipsSection.style.display = 'flex';
      if (urlSection) urlSection.style.display = 'none';
      if (gifGrid) gifGrid.style.display = 'grid';
    });

    tabUrl?.addEventListener('click', () => {
      tabUrl.classList.add('active');
      tabBrowse?.classList.remove('active');
      if (searchBarSection) searchBarSection.style.display = 'none';
      if (tagChipsSection) tagChipsSection.style.display = 'none';
      if (urlSection) urlSection.style.display = 'flex';
      if (gifGrid) gifGrid.style.display = 'none';
    });

    directUrlInput?.addEventListener('input', () => {
      const url = directUrlInput.value.trim();
      if (url && (url.startsWith('http://') || url.startsWith('https://'))) {
        if (directUrlPreview) {
          directUrlPreview.style.display = 'flex';
          directUrlPreview.innerHTML = `<img src="${url}" alt="GIF Preview" style="max-height:140px;max-width:100%;object-fit:contain;" onerror="this.parentElement.style.display='none';">`;
        }
      } else {
        if (directUrlPreview) directUrlPreview.style.display = 'none';
      }
    });

    insertDirectBtn?.addEventListener('click', () => {
      const url = directUrlInput?.value.trim();
      if (!url) {
        showToast('Please enter a GIF image URL', 'warning');
        return;
      }
      closeModal('#gifModal');
      if (window.DocFlow.ImageManager?.insertImageIntoDocument) {
        window.DocFlow.ImageManager.insertImageIntoDocument(url, 'Animated GIF');
      } else {
        window.DocFlow.Editor?.insertHtmlAtCursor(`<img src="${url}" alt="Animated GIF" data-wrap="inline" style="max-width:100%;margin:4px 8px 4px 0;display:inline-block;vertical-align:middle;">&nbsp;`);
      }
      showToast('Animated GIF inserted from URL', 'success');
      if (directUrlInput) directUrlInput.value = '';
      if (directUrlPreview) directUrlPreview.style.display = 'none';
    });

    gifBtn?.addEventListener('click', () => {
      if (window.DocFlow.currentMode !== 'edit') {
        showToast('Open a document in edit mode first', 'info');
        return;
      }
      openModal('#gifModal');
      tabBrowse?.click();
      renderGifs(CURATED_GIFS);
      if (clearSearchBtn) {
        clearSearchBtn.style.display = searchInput?.value ? 'inline-flex' : 'none';
      }
    });

    searchBtn?.addEventListener('click', () => {
      const q = searchInput?.value.trim();
      if (q) searchNetworkGifs(q);
      else renderGifs(CURATED_GIFS);
    });

    searchInput?.addEventListener('input', () => {
      if (clearSearchBtn) {
        clearSearchBtn.style.display = searchInput.value ? 'inline-flex' : 'none';
      }
    });

    clearSearchBtn?.addEventListener('click', () => {
      if (searchInput) {
        searchInput.value = '';
        searchInput.focus();
      }
      if (clearSearchBtn) clearSearchBtn.style.display = 'none';
      renderGifs(CURATED_GIFS);
    });

    searchInput?.addEventListener('keydown', e => {
      if (e.key === 'Enter') {
        e.preventDefault();
        searchBtn?.click();
      }
    });

    $$('#gifModal .gif-tag-chip').forEach(chip => {
      chip.addEventListener('click', () => {
        $$('#gifModal .gif-tag-chip').forEach(c => c.classList.remove('active'));
        chip.classList.add('active');
        const tag = chip.dataset.tag || 'trending';
        if (searchInput) {
          searchInput.value = tag === 'trending' ? '' : tag;
          if (clearSearchBtn) clearSearchBtn.style.display = searchInput.value ? 'inline-flex' : 'none';
        }
        searchNetworkGifs(tag);
      });
    });

    closeBtn?.addEventListener('click', () => closeModal('#gifModal'));
    cancelBtn?.addEventListener('click', () => closeModal('#gifModal'));
  }

  // Direct Document Creator for Ribbon Office Formats (Word, Excel, PPT, PDF - Bug 2)
  function createNewDocDirect(ext, docTitle) {
    let content = '<p><br></p>';
    if (ext === 'xlsx') {
      content = window.DocFlow.FileIO?.createBlankExcelGrid(50, 50) || '<p>Spreadsheet Document</p>';
    } else if (ext === 'pptx') {
      content = window.DocFlow.FileIO?.createBlankPresentation() || '<p>Presentation Document</p>';
    } else if (ext === 'docx') {
      content = '<p><br></p>';
    } else if (ext === 'pdf') {
      openModal('#pdfMergeModal');
      return;
    }

    const fullName = `${docTitle}.${ext}`;
    const tab = window.DocFlow.UI.Tabs.create(fullName, content, ext.toUpperCase(), 'edit');
    window.DocFlow.UI.Tabs.activateTab(tab);
    setTimeout(() => {
      window.DocFlow.Editor?.setCursorToStart?.();
    }, 50);

    if (ext === 'xlsx') {
      setTimeout(setupExcelInteractions, 50);
    }

    Recent.add({
      name: fullName,
      type: ext.toUpperCase(),
      mode: 'edit',
      content: content
    });

    showToast(`Created new document "${fullName}"`, 'success');
  }

  // Office & Embed Helpers (PPT Outside/Nested Slides, Charts, Presentation Slideshow, Excel Sheet Protection)
  function isPptxDocument(customTab = null) {
    const activeTab = customTab || window.DocFlow?.UI?.Tabs?.get(window.DocFlow?.UI?.Tabs?.activeId);
    if (!activeTab) return false;

    const name = (activeTab.name || '').toLowerCase();
    const fileType = (activeTab.fileType || '').toLowerCase();
    const type = (activeTab.type || '').toLowerCase();

    // Explicitly reject all other non-PPT document types to prevent converting other documents to PPT
    if (
      name.endsWith('.docx') || name.endsWith('.doc') || fileType === 'docx' || fileType === 'doc' || type === 'docx' || type === 'doc' ||
      name.endsWith('.xlsx') || name.endsWith('.xls') || name.endsWith('.csv') || fileType === 'xlsx' || fileType === 'xls' || fileType === 'csv' || fileType === 'excel' ||
      name.endsWith('.pdf') || fileType === 'pdf' || type === 'pdf' ||
      name.endsWith('.txt') || fileType === 'txt' ||
      name.endsWith('.html') || name.endsWith('.htm') || fileType === 'html' ||
      name.endsWith('.md') || name.endsWith('.markdown') || fileType === 'md'
    ) {
      return false;
    }

    if (name.endsWith('.pptx') || name.endsWith('.ppt') || fileType === 'pptx' || fileType === 'ppt' || type === 'pptx' || type === 'ppt' || type === 'powerpoint') {
      return true;
    }

    if (activeTab.content && (activeTab.content.includes('pptx-slide-card') || activeTab.content.includes('pptx-slide-wrapper'))) {
      return true;
    }

    return false;
  }

  function isExcelExtensionDoc(customTab = null) {
    const activeTab = customTab || window.DocFlow?.UI?.Tabs?.get(window.DocFlow?.UI?.Tabs?.activeId);
    if (!activeTab) return false;
    const name = (activeTab.name || '').toLowerCase();
    const fileType = (activeTab.fileType || '').toLowerCase();
    const type = (activeTab.type || '').toLowerCase();

    if (
      name.endsWith('.xlsx') || name.endsWith('.xls') || name.endsWith('.csv') ||
      fileType === 'xlsx' || fileType === 'xls' || fileType === 'csv' || fileType === 'excel' ||
      type === 'xlsx' || type === 'xls' || type === 'csv' || type === 'excel'
    ) {
      return true;
    }

    if (
      name.endsWith('.docx') || name.endsWith('.doc') || fileType === 'docx' || fileType === 'doc' || type === 'docx' || type === 'doc' ||
      name.endsWith('.pptx') || name.endsWith('.ppt') || fileType === 'pptx' || fileType === 'ppt' || type === 'pptx' || type === 'ppt' || type === 'powerpoint' ||
      name.endsWith('.pdf') || fileType === 'pdf' || type === 'pdf' ||
      name.endsWith('.txt') || fileType === 'txt' ||
      name.endsWith('.html') || name.endsWith('.htm') || fileType === 'html' ||
      name.endsWith('.md') || name.endsWith('.markdown') || fileType === 'md'
    ) {
      return false;
    }

    return !!document.querySelector('.excel-spreadsheet-container .excel-grid-table');
  }

  function isPdfExtensionDoc(customTab = null) {
    const activeTab = customTab || window.DocFlow?.UI?.Tabs?.get(window.DocFlow?.UI?.Tabs?.activeId);
    if (!activeTab) return false;
    const name = (activeTab.name || '').toLowerCase();
    const fileType = (activeTab.fileType || '').toLowerCase();
    const type = (activeTab.type || '').toLowerCase();

    if (
      name.endsWith('.docx') || name.endsWith('.doc') || fileType === 'docx' || fileType === 'doc' || type === 'docx' || type === 'doc' ||
      name.endsWith('.pptx') || name.endsWith('.ppt') || fileType === 'pptx' || fileType === 'ppt' || type === 'pptx' || type === 'ppt' || type === 'powerpoint' ||
      name.endsWith('.xlsx') || name.endsWith('.xls') || name.endsWith('.csv') || fileType === 'xlsx' || fileType === 'xls' || fileType === 'csv' || fileType === 'excel' ||
      name.endsWith('.txt') || fileType === 'txt' ||
      name.endsWith('.html') || name.endsWith('.htm') || fileType === 'html' ||
      name.endsWith('.md') || name.endsWith('.markdown') || fileType === 'md'
    ) {
      return false;
    }

    return (
      name.endsWith('.pdf') ||
      fileType === 'pdf' ||
      type === 'pdf' ||
      activeTab.mode === 'view' ||
      !!activeTab.pdfDoc
    );
  }

  function requireLayoutFeatureAllowed(feature = 'general') {
    if (isPptxDocument()) {
      showToast('Margins, Page Size, Columns, Header & Footer, and Page Color are not available for PowerPoint (.ppt/.pptx) files', 'warning');
      return false;
    }
    if (isPdfExtensionDoc()) {
      showToast('Margins, Page Size, Columns, Header & Footer, and Page Color are not available for PDF (.pdf) files', 'warning');
      return false;
    }
    if (isExcelExtensionDoc() && (feature === 'header-footer' || feature === 'columns')) {
      showToast(`${feature === 'columns' ? 'Columns' : 'Header & Footer'} are not available on Excel spreadsheets`, 'warning');
      return false;
    }
    return true;
  }

  function requirePptxExtensionAction() {
    if (!isPptxDocument()) {
      showToast('Open a PowerPoint (.ppt/.pptx) presentation first to use PPT tools', 'warning');
      return false;
    }
    return true;
  }

  function requireExcelExtensionAction() {
    if (!isExcelExtensionDoc()) {
      showToast('Open an Excel (.xlsx/.xls/.csv) spreadsheet first to use this tool', 'warning');
      return false;
    }
    return true;
  }

  // Unified PPT Slide Free-Arrangement Helpers (eliminates flex gaps & overlapping drops)
  function dragPptSlideElementTo(card, el, targetLeft, targetTop) {
    if (!card || !el) return;
    if (getComputedStyle(card).position === 'static') {
      card.style.position = 'relative';
    }
    if (!card.contains(el)) {
      card.appendChild(el);
    }
    if (getComputedStyle(el).position !== 'absolute') {
      const cRect = card.getBoundingClientRect();
      const eRect = el.getBoundingClientRect();
      if (!el.style.width || el.style.width === '100%') {
        const clampedW = Math.min(Math.max(120, Math.round(eRect.width || 240)), Math.max(120, card.clientWidth - 28));
        el.style.width = clampedW + 'px';
      }
      el.style.position = 'absolute';
      el.style.left = Math.round(eRect.left - cRect.left) + 'px';
      el.style.top = Math.round(eRect.top - cRect.top) + 'px';
    }
    el.style.setProperty('margin', '0', 'important');
    el.style.float = 'none';
    if (el.dataset) {
      el.dataset.wrap = 'slide-free';
      delete el.dataset.align;
    }

    const cardW = card.clientWidth || card.offsetWidth || 780;
    const cardH = card.clientHeight || card.offsetHeight || 480;
    const elW = (el.offsetWidth > 8 ? el.offsetWidth : parseFloat(el.style.width)) || 120;
    const elH = (el.offsetHeight > 8 ? el.offsetHeight : parseFloat(el.style.height)) || (el.tagName === 'IMG' ? 160 : 60);

    const minPad = 6;
    const maxLeft = Math.max(minPad, cardW - elW - minPad);
    const maxTop = Math.max(minPad, cardH - elH - minPad);
    const left = Math.round(Math.max(minPad, Math.min(maxLeft, targetLeft)));
    const top = Math.round(Math.max(minPad, Math.min(maxTop, targetTop)));

    el.style.position = 'absolute';
    el.style.left = left + 'px';
    el.style.top = top + 'px';
    if (!el.style.zIndex || parseInt(el.style.zIndex, 10) < 10) {
      el.style.zIndex = '15';
    }
    return { left, top };
  }

  function placePptSlideElement(card, el, opts = {}) {
    if (!card || !el) return;
    card.querySelector('.slide-placeholder-text')?.remove();
    if (getComputedStyle(card).position === 'static') {
      card.style.position = 'relative';
    }

    // Remove stray empty spacer paragraphs/text nodes that create dead vertical gaps
    Array.from(card.childNodes).forEach(node => {
      if (node.nodeType === Node.TEXT_NODE && /^[\s\u00A0]*$/.test(node.textContent || '')) {
        node.remove();
      } else if (
        node.nodeType === Node.ELEMENT_NODE &&
        node !== el &&
        node.tagName === 'P' &&
        (node.textContent || '').trim() === '' &&
        node.children.length <= 1 &&
        (!node.firstElementChild || node.firstElementChild.tagName === 'BR')
      ) {
        if (card.children.length > 0) node.remove();
      }
    });

    const cardW = card.clientWidth || card.offsetWidth || 780;
    const cardH = card.clientHeight || card.offsetHeight || 480;
    const pad = 20;

    el.style.setProperty('margin', '0', 'important');
    el.style.float = 'none';
    el.style.position = 'absolute';
    if (el.dataset) {
      el.dataset.wrap = 'slide-free';
      delete el.dataset.align;
    }

    if (!card.contains(el)) {
      card.appendChild(el);
    }

    // Ensure element fits cleanly within slide bounds
    const maxAllowW = Math.max(120, cardW - pad * 2);
    const maxAllowH = Math.max(60, cardH - pad * 2);
    if (opts.maxWidth && (!el.style.width || el.style.width === '100%')) {
      el.style.width = Math.min(opts.maxWidth, maxAllowW) + 'px';
    } else if (el.style.width === '100%') {
      el.style.width = Math.min(opts.defaultW || 340, maxAllowW) + 'px';
    }

    const cRect = card.getBoundingClientRect();
    const eRect = el.getBoundingClientRect();
    const elW = Math.min(maxAllowW, Math.round((eRect.width > 8 ? eRect.width : parseFloat(el.style.width)) || opts.defaultW || 220));
    const elH = Math.min(maxAllowH, Math.round((eRect.height > 8 ? eRect.height : parseFloat(el.style.height)) || opts.defaultH || (el.tagName === 'IMG' ? 160 : 100)));

    // Highest z-index on slide so new elements layer cleanly
    let maxZ = 10;
    card.querySelectorAll('[style*="z-index"]').forEach(sib => {
      if (sib !== el) {
        const z = parseInt(sib.style.zIndex, 10);
        if (!isNaN(z) && z > maxZ) maxZ = z;
      }
    });
    el.style.zIndex = String(Math.min(90, maxZ + 1));

    if (typeof opts.x === 'number' && typeof opts.y === 'number') {
      return dragPptSlideElementTo(card, el, opts.x, opts.y);
    }

    // Collect occupied boxes of existing children relative to card (handles pre-decode images too)
    const occupied = [];
    Array.from(card.children).forEach(child => {
      if (child === el || child.classList.contains('slide-placeholder-text') || child.classList.contains('slide-overflow-warning')) return;
      const cr = child.getBoundingClientRect();
      const cw = cr.width > 8 ? cr.width : (parseFloat(child.style.width) || (child.tagName === 'IMG' ? 220 : 160));
      const ch = cr.height > 8 ? cr.height : (parseFloat(child.style.height) || (child.tagName === 'IMG' ? 160 : 80));
      const cl = cr.width > 8 ? (cr.left - cRect.left) : (parseFloat(child.style.left) || pad);
      const ct = cr.height > 8 ? (cr.top - cRect.top) : (parseFloat(child.style.top) || pad);
      if (cw > 0 && ch > 0) {
        occupied.push({
          left: cl - 8,
          top: ct - 8,
          right: cl + cw + 8,
          bottom: ct + ch + 8
        });
      }
    });

    const maxX = Math.max(pad, cardW - elW - pad);
    const maxY = Math.max(pad, cardH - elH - pad);
    let chosenX = pad;
    let chosenY = pad;
    let found = false;

    for (let y = pad; y <= maxY && !found; y += 28) {
      for (let x = pad; x <= maxX; x += 32) {
        const overlaps = occupied.some(b =>
          x < b.right && (x + elW) > b.left && y < b.bottom && (y + elH) > b.top
        );
        if (!overlaps) {
          chosenX = x;
          chosenY = y;
          found = true;
          break;
        }
      }
    }

    if (!found) {
      const idx = Math.max(0, occupied.length);
      chosenX = Math.min(maxX, pad + ((idx * 32) % Math.max(40, maxX - pad)));
      chosenY = Math.min(maxY, pad + ((idx * 28) % Math.max(40, maxY - pad)));
    }

    return dragPptSlideElementTo(card, el, chosenX, chosenY);
  }

  // PowerPoint Slide Deck Management & Sidebar (Issue 1 & 5)
  let currentActiveSlideIndex = 0;

  function isSlideOverflowing(slideCard) {
    if (!slideCard) return false;
    if (slideCard.scrollHeight > (slideCard.clientHeight + 2)) return true;
    if (slideCard.scrollWidth > (slideCard.clientWidth + 2)) return true;
    const bounded = slideCard.querySelectorAll('.slide-content-box, .slide-nested-card, .slide-freeform-rect, .slide-title-box, .pptx-slide-body');
    for (const el of bounded) {
      const cs = window.getComputedStyle(el);
      if (cs.overflowY === 'hidden' || (el.style.maxHeight && el.style.maxHeight !== 'none')) {
        if (el.scrollHeight > (el.clientHeight + 2)) return true;
      }
      if (el.scrollWidth > (el.clientWidth + 4)) return true;
    }
    return false;
  }

  function manageCurrentSlideFit(slideCard) {
    if (!slideCard || !isSlideOverflowing(slideCard)) return true;

    // Try managing within current slide boundaries via wrapping/spacing compaction (never shrinks font size)
    slideCard.querySelectorAll('.slide-content-box, .slide-nested-card, .slide-freeform-rect, .slide-title-box, .pptx-slide-body, p, div').forEach(el => {
      if (el.scrollWidth > (el.clientWidth + 2)) {
        el.style.overflowWrap = 'anywhere';
        el.style.wordBreak = 'break-word';
      }
    });

    if (isSlideOverflowing(slideCard)) {
      const spaceEls = slideCard.querySelectorAll('.slide-content-box, .slide-title-box, .pptx-slide-body, .slide-nested-card, p, h1, h2, h3, h4');
      spaceEls.forEach(el => {
        const cs = window.getComputedStyle(el);
        const mt = parseFloat(cs.marginTop) || 0;
        const mb = parseFloat(cs.marginBottom) || 0;
        if (mt > 4) el.style.marginTop = '4px';
        if (mb > 4) el.style.marginBottom = '4px';
      });
    }

    return !isSlideOverflowing(slideCard);
  }

  function applyPptSlideSize(ratioKey = '16:9', notify = true) {
    const is43 = ratioKey === '4:3';
    document.body.classList.toggle('ppt-standard-4-3', is43);
    const editor = $('#editor');
    if (editor) {
      editor.dataset.slideRatio = ratioKey;
      editor.querySelectorAll('.pptx-slide-wrapper, .pptx-slide-card').forEach(el => {
        el.dataset.slideRatio = ratioKey;
        if (el.classList.contains('pptx-slide-wrapper')) {
          el.style.maxWidth = is43 ? '720px' : '850px';
        }
      });
      editor.querySelectorAll('.pptx-slide-card').forEach(card => {
        checkSlideOverflow(card, false);
      });
    }
    const labelEl = $('#pptSlideSizeLabel');
    if (labelEl) labelEl.textContent = ratioKey;
    $$('#pptSlideSizePopover .spacing-opt-item[data-ppt-ratio]').forEach(el => {
      el.classList.toggle('active', el.dataset.pptRatio === ratioKey);
    });
    if (notify) {
      showToast(is43 ? 'Slide Size: Standard 4:3 (10 × 7.5 in)' : 'Slide Size: Widescreen 16:9 (13.333 × 7.5 in)', 'info');
    }
  }

  function checkSlideOverflow(slideCard, showToastNotice = false, forceWarn = false) {
    if (!slideCard) return false;
    const wrapper = slideCard.closest('.pptx-slide-wrapper') || slideCard;
    let warningPill = wrapper.querySelector('.slide-overflow-warning');
    const isOverflowing = isSlideOverflowing(slideCard);

    if (slideCard._warnClearTimer) {
      clearTimeout(slideCard._warnClearTimer);
      slideCard._warnClearTimer = null;
    }

    if (isOverflowing || forceWarn) {
      slideCard.classList.add('has-overflow');
      if (!warningPill) {
        warningPill = document.createElement('div');
        warningPill.className = 'slide-overflow-warning';
        warningPill.innerHTML = `
          <i class="fas fa-triangle-exclamation" style="color:#b45309;"></i>
          <span>Slide limit reached — shorten text or add a new slide.</span>
        `;
        wrapper.appendChild(warningPill);
      }
      if (!isOverflowing && forceWarn) {
        slideCard._warnClearTimer = setTimeout(() => {
          if (!isSlideOverflowing(slideCard)) {
            slideCard.classList.remove('has-overflow');
            wrapper.querySelector('.slide-overflow-warning')?.remove();
          }
        }, 3200);
      }
      if (showToastNotice && !slideCard._overflowToastShown) {
        slideCard._overflowToastShown = true;
        showToast('Slide is full — cannot type beyond slide boundaries.', 'warning');
        setTimeout(() => { slideCard._overflowToastShown = false; }, 2500);
      }
    } else {
      slideCard.classList.remove('has-overflow');
      if (warningPill) warningPill.remove();
    }
    return isOverflowing;
  }

  function autoFitSlideText(slideCard, notifyUser = true) {
    if (!slideCard) return;
    const textEls = Array.from(slideCard.querySelectorAll(
      '.pptx-slide-body, .slide-content-box, .slide-freeform-rect, .slide-nested-card, p, li, h1, h2, h3, h4, .slide-title-box, .pptx-slide-title'
    ));
    if (!textEls.length) textEls.push(slideCard);

    let attempts = 0;
    while (slideCard.scrollHeight > (slideCard.clientHeight + 2) && attempts < 16) {
      let anyReduced = false;
      textEls.forEach(el => {
        const curSize = parseFloat(window.getComputedStyle(el).fontSize) || 14;
        if (curSize > 9) {
          el.style.fontSize = `${Math.max(9, curSize - 1)}px`;
          anyReduced = true;
        }
      });
      if (!anyReduced) break;
      attempts++;
    }

    checkSlideOverflow(slideCard, false);
    window.DocFlow.Editor?.notifyChange?.();
    if (notifyUser) {
      if (slideCard.scrollHeight <= (slideCard.clientHeight + 2)) {
        showToast('Text auto-fitted within slide boundaries', 'success');
      } else {
        showToast('Minimum font size reached. Please shorten text or add a new slide.', 'warning');
      }
    }
  }

  function updatePptSidebar() {
    const isPpt = isPptxDocument() && window.DocFlow?.currentMode !== 'empty';
    const sidebar = $('#pptxSlideSidebar');
    const editor = $('#editor');
    if (!editor) return;

    document.body.classList.toggle('slide-deck-mode', isPpt);

    if (!isPpt) {
      document.body.classList.remove('ppt-standard-4-3');
      if (sidebar) sidebar.style.display = 'none';
      editor.classList.remove('is-pptx-deck');
      editor.querySelectorAll('.pptx-slide-wrapper').forEach(w => w.style.display = '');
      if (window.DocFlow.currentMode === 'edit' &&
        !document.body.classList.contains('reading-mode') &&
        !(typeof isDocLocked === 'function' && isDocLocked()) &&
        !editor.querySelector('.excel-spreadsheet-container')) {
        editor.contentEditable = 'true';
      }
      return;
    }

    // Isolate #editor canvas from native contentEditable deletions (only slide card contents are editable)
    editor.contentEditable = 'false';

    const deckIs43 = editor.dataset.slideRatio === '4:3' || !!editor.querySelector('[data-slide-ratio="4:3"]');
    document.body.classList.toggle('ppt-standard-4-3', deckIs43);
    const szLabel = $('#pptSlideSizeLabel');
    if (szLabel) szLabel.textContent = deckIs43 ? '4:3' : '16:9';
    $$('#pptSlideSizePopover .spacing-opt-item[data-ppt-ratio]').forEach(el => {
      el.classList.toggle('active', el.dataset.pptRatio === (deckIs43 ? '4:3' : '16:9'));
    });

    if (sidebar) sidebar.style.display = 'flex';
    editor.classList.add('is-pptx-deck');

    let slideWrappers = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));

    if (slideWrappers.length === 0) {
      const bareCards = Array.from(editor.querySelectorAll('.pptx-slide-card'));
      if (bareCards.length > 0) {
        bareCards.forEach(card => {
          if (!card.closest('.pptx-slide-wrapper')) {
            const wrap = document.createElement('div');
            wrap.className = 'pptx-slide-wrapper';
            wrap.contentEditable = 'false';
            wrap.style.cssText = 'position:relative;margin:28px auto;max-width:850px;';
            card.parentNode.insertBefore(wrap, card);
            wrap.appendChild(card);
          }
        });
        slideWrappers = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));
      }
    }

    if (slideWrappers.length === 0) {
      editor.innerHTML = createEmptySlideHtml();
      slideWrappers = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));
    }

    const lockSlides = document.body.classList.contains('reading-mode') || (typeof isDocLocked === 'function' && isDocLocked());
    slideWrappers.forEach(w => {
      w.contentEditable = 'false';
      const card = w.querySelector('.pptx-slide-card');
      if (card) card.contentEditable = lockSlides ? 'false' : 'true';
    });

    currentActiveSlideIndex = Math.max(0, Math.min(currentActiveSlideIndex, slideWrappers.length - 1));

    const slideCountEl = $('#pptxSlideCount');
    if (slideCountEl) slideCountEl.textContent = slideWrappers.length;

    // Display ONLY the slide selected by the user, not all slides at once (Issue 5)
    slideWrappers.forEach((w, idx) => {
      if (idx === currentActiveSlideIndex) {
        w.style.display = 'block';
        w.classList.add('active-slide');
      } else {
        w.style.display = 'none';
        w.classList.remove('active-slide');
      }
    });

    // Populate Sidebar Thumbnails (preserve scroll position so clicking a slide doesn't jump to top)
    const thumbsContainer = $('#pptxSidebarThumbnails');
    if (thumbsContainer) {
      if (!thumbsContainer._delegated) {
        thumbsContainer._delegated = true;
        thumbsContainer.addEventListener('click', e => {
          const delBtn = e.target.closest('.pptx-thumbnail-delete-btn');
          if (delBtn) {
            e.stopPropagation();
            if (document.body.classList.contains('reading-mode')) {
              showToast('Slide editing is disabled in Read Mode', 'info');
              return;
            }
            const idx = parseInt(delBtn.dataset.deleteIdx, 10);
            deletePptSlide(idx);
            return;
          }
          const thumb = e.target.closest('.pptx-thumbnail-item');
          if (thumb) {
            const idx = parseInt(thumb.dataset.slideIndex, 10);
            if (!isNaN(idx)) selectPptSlide(idx, { fromSidebar: true, preserveSidebarScroll: true });
          }
        });
      }
      const prevThumbScrollTop = thumbsContainer.scrollTop;
      const prevThumbScrollLeft = thumbsContainer.scrollLeft;
      thumbsContainer.innerHTML = '';
      slideWrappers.forEach((w, idx) => {
        const card = w.querySelector('.pptx-slide-card') || w;
        const titleText = card.querySelector('.pptx-slide-title, .slide-title-box, h1, h2, h3, h4')?.textContent.trim() || `Slide ${idx + 1}`;
        const snippetText = (card.innerText || '').replace(titleText, '').trim().substring(0, 60);

        const thumb = document.createElement('div');
        thumb.className = `pptx-thumbnail-item ${idx === currentActiveSlideIndex ? 'active' : ''}`;
        thumb.dataset.slideIndex = idx;
        thumb.innerHTML = `
          <div class="pptx-thumbnail-num">${idx + 1}</div>
          <div class="pptx-thumbnail-card-wrap">
            <div class="pptx-thumbnail-preview">
              <div style="font-weight:700;color:var(--text-primary);margin-bottom:2px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escHtml(titleText)}</div>
              <div style="font-size:7.5px;color:var(--text-muted);overflow:hidden;text-overflow:ellipsis;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;">${escHtml(snippetText || 'Empty slide')}</div>
            </div>
            <button class="pptx-thumbnail-delete-btn" data-delete-idx="${idx}" title="Delete slide ${idx + 1}">
              <i class="fas fa-trash-can"></i>
            </button>
          </div>
        `;
        thumbsContainer.appendChild(thumb);
      });
      thumbsContainer.scrollTop = prevThumbScrollTop;
      thumbsContainer.scrollLeft = prevThumbScrollLeft;
      if (window.innerWidth <= 768 && !opts?.preserveScroll && !opts?.preserveSidebarScroll && !opts?.fromSidebar) {
        const activeThumb = thumbsContainer.querySelector('.pptx-thumbnail-item.active');
        if (activeThumb) {
          try {
            activeThumb.scrollIntoView({ behavior: 'smooth', block: 'nearest', inline: 'nearest' });
          } catch (_) { }
        }
      }
    }
  }

  function selectPptSlide(index, opts = {}) {
    currentActiveSlideIndex = index;
    updatePptSidebar(opts);
    const editor = $('#editor');
    if (editor) {
      const slides = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));
      const activeWrapper = slides[currentActiveSlideIndex];
      if (activeWrapper) {
        if (!opts?.preserveScroll) {
          activeWrapper.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        }
        if (!document.body.classList.contains('reading-mode')) {
          const focusable = activeWrapper.querySelector('.slide-title-box, .slide-content-box, [contenteditable="true"]') || activeWrapper.querySelector('.pptx-slide-card');
          if (focusable && (!opts?.preserveScroll || !window.DocFlow?.Editor?.isMobileView?.())) {
            try { focusable.focus({ preventScroll: true }); } catch (_) { focusable.focus(); }
            clearSlidePlaceholder(activeWrapper.querySelector('.pptx-slide-card'));
          }
        }
      }
    }
  }

  function deletePptSlide(index) {
    if (document.body.classList.contains('reading-mode')) {
      showToast('Slide editing is disabled in Read Mode', 'info');
      return;
    }
    const editor = $('#editor');
    if (!editor) return;
    const slides = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));
    if (index >= 0 && index < slides.length) {
      if (slides.length <= 1) {
        showToast('Presentation must have at least one slide', 'warning');
        return;
      }
      // Save Undo snapshot so Ctrl+Z restores deleted slide
      window.DocFlow.Editor?.saveSnapshot?.();
      slides[index].remove();
      if (currentActiveSlideIndex >= slides.length - 1) {
        currentActiveSlideIndex = Math.max(0, slides.length - 2);
      }
      window.DocFlow.Editor?.notifyChange();
      updatePptSidebar();
      showToast('Slide deleted. Press Ctrl+Z to undo', 'info');
    }
  }

  function duplicatePptSlide() {
    if (document.body.classList.contains('reading-mode')) {
      showToast('Slide editing is disabled in Read Mode', 'info');
      return;
    }
    const editor = $('#editor');
    if (!editor) return;
    const slides = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));
    if (currentActiveSlideIndex >= 0 && currentActiveSlideIndex < slides.length) {
      window.DocFlow.Editor?.saveSnapshot?.();
      const current = slides[currentActiveSlideIndex];
      const clone = current.cloneNode(true);
      current.insertAdjacentElement('afterend', clone);
      window.DocFlow.Editor?.notifyChange();
      selectPptSlide(currentActiveSlideIndex + 1);
      showToast('Slide duplicated', 'success');
    }
  }

  function movePptSlide(direction) {
    const editor = $('#editor');
    if (!editor) return;
    const slides = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));
    if (!slides.length) {
      showToast('No presentation slides found to move', 'info');
      return;
    }
    const idx = currentActiveSlideIndex;
    if (direction === -1 && idx > 0) {
      window.DocFlow.Editor?.saveSnapshot?.();
      slides[idx - 1].insertAdjacentElement('beforebegin', slides[idx]);
      selectPptSlide(idx - 1);
      window.DocFlow.Editor?.notifyChange();
      showToast(`Slide moved up to position ${idx}`, 'success');
    } else if (direction === 1 && idx < slides.length - 1) {
      window.DocFlow.Editor?.saveSnapshot?.();
      slides[idx + 1].insertAdjacentElement('afterend', slides[idx]);
      selectPptSlide(idx + 1);
      window.DocFlow.Editor?.notifyChange();
      showToast(`Slide moved down to position ${idx + 2}`, 'success');
    } else if (direction === -1) {
      showToast('Slide is already at the top', 'info');
    } else {
      showToast('Slide is already at the bottom', 'info');
    }
  }

  function createEmptySlideHtml(layout = 'blank', inheritSource = null) {
    if (!inheritSource) {
      const slides = Array.from(document.querySelectorAll('#editor .pptx-slide-wrapper'));
      if (slides.length > 0) {
        inheritSource = slides[currentActiveSlideIndex] || slides[slides.length - 1];
      }
    }

    let inheritedTransition = 'none';
    let inheritedBg = 'background:var(--bg-secondary);';
    let inheritedColor = '';
    let inheritedFont = '';
    let inheritedThemeAttr = '';

    if (inheritSource) {
      const wrapper = inheritSource.closest('.pptx-slide-wrapper') || inheritSource;
      inheritedTransition = wrapper.getAttribute('data-transition') || 'none';
      const card = wrapper.querySelector('.pptx-slide-card') || wrapper;
      if (card) {
        if (card.dataset.theme) inheritedThemeAttr = ` data-theme="${card.dataset.theme}"`;
        if (card.style.background) inheritedBg = `background:${card.style.background};`;
        else if (card.style.backgroundColor) inheritedBg = `background-color:${card.style.backgroundColor};`;
        if (card.style.color) inheritedColor = `color:${card.style.color};`;
        if (card.style.fontFamily) inheritedFont = `font-family:${card.style.fontFamily};`;
      }
    }

    let bodyContent = `<p class="slide-placeholder-text" style="color:var(--text-muted);font-style:italic;margin:0;">Empty slide. Click here or use the "+" button at top-right to add rectangle, shapes, or bullet points...</p>`;
    if (layout === 'title') {
      bodyContent = `<div class="slide-title-box" contenteditable="true" style="font-size:32px;font-weight:700;color:var(--text-primary);text-align:center;padding:24px 16px 8px;min-height:50px;">Presentation Title</div><div class="slide-content-box" contenteditable="true" style="font-size:18px;color:var(--text-muted);text-align:center;padding:8px 16px;min-height:36px;">Subtitle / Presenter Name</div>`;
    } else if (layout === 'title-box') {
      bodyContent = `<div class="slide-title-box" contenteditable="true" style="font-size:26px;font-weight:700;color:var(--text-primary);border:1.5px dashed var(--border);border-radius:6px;padding:12px 16px;margin-bottom:18px;min-height:50px;">Click to add Title</div><div class="slide-content-box" contenteditable="true" style="font-size:16px;line-height:1.6;color:var(--text-secondary);border:1.5px dashed var(--border);border-radius:6px;padding:16px;min-height:180px;">Click to add text, bullet points, or paste content...</div>`;
    } else if (layout === 'split') {
      bodyContent = `<div style="display:grid;grid-template-columns:1fr 1fr;gap:20px;margin:12px 0;min-height:220px;"><div class="slide-freeform-rect" contenteditable="true" style="border:1.5px dashed var(--border);border-radius:8px;padding:16px;"><h4>Left Column</h4><p>Click to edit...</p></div><div class="slide-freeform-rect" contenteditable="true" style="border:1.5px dashed var(--border);border-radius:8px;padding:16px;"><h4>Right Column</h4><p>Click to edit...</p></div></div>`;
    } else if (layout === 'cards') {
      bodyContent = `<div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:16px;margin:12px 0;min-height:180px;"><div class="slide-nested-card" contenteditable="true" style="border:1px solid var(--border);border-radius:8px;padding:14px;"><h4>Card 1</h4><p>Details...</p></div><div class="slide-nested-card" contenteditable="true" style="border:1px solid var(--border);border-radius:8px;padding:14px;"><h4>Card 2</h4><p>Details...</p></div><div class="slide-nested-card" contenteditable="true" style="border:1px solid var(--border);border-radius:8px;padding:14px;"><h4>Card 3</h4><p>Details...</p></div></div>`;
    } else if (layout === 'section-header') {
      bodyContent = `<div style="margin:auto 0;text-align:left;padding:24px 20px;"><div class="slide-title-box" contenteditable="true" style="font-size:36px;font-weight:800;color:var(--text-primary);margin-bottom:12px;border-bottom:3px solid var(--accent);padding-bottom:10px;">Section Header</div><div class="slide-content-box" contenteditable="true" style="font-size:18px;color:var(--text-muted);line-height:1.5;">Section description or chapter summary...</div></div>`;
    } else if (layout === 'comparison') {
      bodyContent = `<div class="slide-title-box" contenteditable="true" style="font-size:26px;font-weight:700;color:var(--text-primary);border-bottom:2px solid var(--border);padding-bottom:10px;margin-bottom:16px;">Comparison</div><div style="display:grid;grid-template-columns:1fr 1fr;gap:20px;flex:1;"><div style="display:flex;flex-direction:column;gap:8px;"><div contenteditable="true" style="font-size:18px;font-weight:700;color:var(--accent);padding:4px 8px;border-bottom:1.5px solid var(--border);">Option A</div><div contenteditable="true" style="flex:1;border:1.5px dashed var(--border);border-radius:6px;padding:12px;font-size:15px;line-height:1.5;">Points for Option A...</div></div><div style="display:flex;flex-direction:column;gap:8px;"><div contenteditable="true" style="font-size:18px;font-weight:700;color:var(--accent);padding:4px 8px;border-bottom:1.5px solid var(--border);">Option B</div><div contenteditable="true" style="flex:1;border:1.5px dashed var(--border);border-radius:6px;padding:12px;font-size:15px;line-height:1.5;">Points for Option B...</div></div></div>`;
    } else if (layout === 'title-only') {
      bodyContent = `<div class="slide-title-box" contenteditable="true" style="font-size:28px;font-weight:700;color:var(--text-primary);border-bottom:2px solid var(--border);padding-bottom:10px;margin-bottom:16px;">Click to add Title</div><div style="flex:1;min-height:220px;" contenteditable="true"><p style="color:var(--text-muted);font-style:italic;">Click to add content or objects...</p></div>`;
    } else if (layout === 'content-caption') {
      bodyContent = `<div style="display:grid;grid-template-columns:1.8fr 1fr;gap:24px;flex:1;align-items:stretch;"><div contenteditable="true" style="border:1.5px dashed var(--border);border-radius:8px;padding:20px;font-size:16px;line-height:1.6;display:flex;align-items:center;justify-content:center;background:var(--bg-tertiary);"><i class="fas fa-chart-pie" style="font-size:48px;color:var(--text-muted);opacity:0.6;"></i></div><div style="display:flex;flex-direction:column;justify-content:center;"><div contenteditable="true" style="font-size:24px;font-weight:700;color:var(--text-primary);margin-bottom:10px;">Content Title</div><div contenteditable="true" style="font-size:15px;color:var(--text-secondary);line-height:1.6;">Detailed caption or explanatory notes describing the visual...</div></div></div>`;
    } else if (layout === 'picture-caption') {
      bodyContent = `<div style="display:flex;flex-direction:column;flex:1;gap:14px;"><div contenteditable="true" style="flex:1;min-height:220px;border:2px dashed var(--border);border-radius:8px;display:flex;align-items:center;justify-content:center;background:var(--bg-tertiary);"><i class="fas fa-image" style="font-size:48px;color:var(--text-muted);opacity:0.5;"></i><span style="margin-left:12px;font-size:14px;color:var(--text-muted);">Click to insert or drag image</span></div><div><div contenteditable="true" style="font-size:20px;font-weight:700;color:var(--text-primary);margin-bottom:4px;">Picture Title</div><div contenteditable="true" style="font-size:14px;color:var(--text-muted);">Picture caption and credits...</div></div></div>`;
    } else if (layout === 'quote-slide') {
      bodyContent = `<div style="margin:auto 0;text-align:center;padding:24px;"><i class="fas fa-quote-left" style="font-size:36px;color:var(--accent);opacity:0.4;margin-bottom:16px;display:block;"></i><blockquote contenteditable="true" style="font-size:26px;font-style:italic;line-height:1.5;color:var(--text-primary);margin:0 0 16px;font-family:Georgia,serif;">"Type your impactful quote or key message here..."</blockquote><div contenteditable="true" style="font-size:16px;font-weight:700;color:var(--text-secondary);letter-spacing:1px;text-transform:uppercase;">— Author Name, Title</div></div>`;
    }

    return `
      <div class="pptx-slide-wrapper" contenteditable="false" data-transition="${inheritedTransition}" style="position:relative;margin:28px auto;max-width:850px;">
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
            <button class="slide-plus-menu-item" data-action="layout-title-box"><i class="fas fa-table-cells-large" style="color:#ea580c;"></i> Title & Box</button>
            <button class="slide-plus-menu-item" data-action="layout-blank"><i class="fas fa-square" style="color:#94a3b8;"></i> Blank Canvas</button>
            <button class="slide-plus-menu-item" data-action="layout-split"><i class="fas fa-columns" style="color:#f59e0b;"></i> Split 2 Columns</button>
            <button class="slide-plus-menu-item" data-action="layout-cards"><i class="fas fa-table-cells-large" style="color:#06b6d4;"></i> 3 Card Blocks</button>
            <div class="slide-plus-menu-sep"></div>
            <button class="slide-plus-menu-item" data-action="textbox"><i class="fas fa-font" style="color:#0284c7;"></i> Text Box</button>
            <button class="slide-plus-menu-item" data-action="bg-image"><i class="fas fa-image" style="color:#10b981;"></i> Background Image</button>
            <div class="slide-plus-menu-sep"></div>
            <button class="slide-plus-menu-item slide-plus-next-btn" data-action="add-next-slide"><i class="fas fa-circle-plus" style="color:#ea580c;"></i> Add Next Slide</button>
          </div>
        </div>
        <div class="pptx-slide-card"${inheritedThemeAttr} contenteditable="true" style="aspect-ratio:16/9;width:100%;max-width:850px;min-height:520px;height:auto;max-height:none;overflow:visible;${inheritedBg}${inheritedColor}${inheritedFont}border:1px solid var(--border);border-radius:12px;padding:36px;box-shadow:var(--shadow-md);outline:none;position:relative;box-sizing:border-box;word-break:break-word;overflow-wrap:break-word;display:flex;flex-direction:column;">
          ${bodyContent}
        </div>
      </div>`;
  }

  function insertPptSlide(isNested = false, layout = 'blank') {
    if (document.body.classList.contains('reading-mode')) {
      showToast('Slide adding is disabled in Read Mode', 'info');
      return;
    }
    if (window.DocFlow.currentMode !== 'edit') {
      showToast('Open a document in edit mode first', 'info');
      return;
    }
    if (!isPptxDocument()) {
      showToast('PPT slides can only be added to PowerPoint (.pptx) documents', 'warning');
      return;
    }

    const sel = window.getSelection();
    let parentWrapper = null;
    if (sel && sel.rangeCount) {
      let node = sel.getRangeAt(0).commonAncestorContainer;
      if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;
      parentWrapper = node.closest('.pptx-slide-wrapper') || node.closest('.pptx-slide-card');
    }
    const slides = Array.from(document.querySelectorAll('#editor .pptx-slide-wrapper'));
    if (!parentWrapper && slides.length > 0) {
      parentWrapper = slides[currentActiveSlideIndex] || slides[slides.length - 1];
    }

    window.DocFlow.Editor?.saveSnapshot?.();

    if (!isNested && parentWrapper) {
      const topWrapper = parentWrapper.closest('.pptx-slide-wrapper') || parentWrapper;
      const slidesList = Array.from(document.querySelectorAll('#editor .pptx-slide-wrapper'));
      const curIdx = slidesList.indexOf(topWrapper);
      topWrapper.insertAdjacentHTML('afterend', createEmptySlideHtml(layout, topWrapper));
      window.DocFlow.Editor?.notifyChange();
      updatePptSidebar();
      selectPptSlide(curIdx >= 0 ? curIdx + 1 : currentActiveSlideIndex + 1);
      showToast('New Presentation Slide added (inherited theme & layout)', 'success');
    } else if (isNested && parentWrapper) {
      const card = parentWrapper.querySelector('.pptx-slide-card') || parentWrapper;
      clearSlidePlaceholder(card);
      card.insertAdjacentHTML('beforeend', `
        <div class="slide-nested-card" contenteditable="true" style="border:1px solid var(--border);border-radius:8px;padding:18px;margin:12px 0;background:var(--bg-primary);box-shadow:var(--shadow-sm);">
          <h4 style="margin:0 0 8px;color:var(--text-primary);font-size:16px;">Nested Card Title</h4>
          <p style="margin:0;color:var(--text-secondary);font-size:14px;">Nested card content...</p>
        </div>`);
      window.DocFlow.Editor?.notifyChange();
      showToast('Nested Slide Card added (Inside)', 'success');
    } else {
      const editor = $('#editor');
      if (editor) {
        editor.insertAdjacentHTML('beforeend', createEmptySlideHtml(layout, parentWrapper));
        window.DocFlow.Editor?.notifyChange();
        updatePptSidebar();
        const count = editor.querySelectorAll('.pptx-slide-wrapper').length;
        selectPptSlide(Math.max(0, count - 1));
        showToast('Presentation slide inserted (inherited theme)', 'success');
      }
    }
  }

  function clearSlidePlaceholder(slideCard, autoCreateLine = false) {
    if (!slideCard) return;
    const hint = slideCard.querySelector('.slide-placeholder-text');
    if (hint) {
      hint.remove();
      if (autoCreateLine) {
        let targetEl = slideCard.querySelector('.slide-content-box, .pptx-slide-body, .slide-title-box, .ppt-free-text, p.ppt-flow-line');
        if (!targetEl) {
          targetEl = document.createElement('p');
          targetEl.className = 'ppt-flow-line';
          targetEl.innerHTML = '<br>';
          slideCard.appendChild(targetEl);
        }
        const sel = window.getSelection();
        if (sel) {
          const range = document.createRange();
          range.selectNodeContents(targetEl);
          range.collapse(false);
          sel.removeAllRanges();
          sel.addRange(range);
        }
      }
      window.DocFlow.Editor?.notifyChange();
    }
  }

  function setupSlideInteractions() {
    const editor = $('#editor');
    if (!editor) return;

    editor.addEventListener('click', e => {
      const plusBtn = e.target.closest('.slide-plus-action-btn');
      if (plusBtn) {
        e.preventDefault();
        e.stopPropagation();
        if (document.body.classList.contains('reading-mode')) return;
        const actionBar = plusBtn.closest('.slide-quick-action-bar');
        const menu = actionBar?.querySelector('.slide-plus-menu');
        document.querySelectorAll('.slide-plus-menu.open').forEach(m => {
          if (m !== menu) m.classList.remove('open');
        });
        if (menu) menu.classList.toggle('open');
        return;
      }

      const menuItem = e.target.closest('.slide-plus-menu-item, .slide-shape-quick-btn');
      if (menuItem) {
        e.preventDefault();
        e.stopPropagation();
        if (document.body.classList.contains('reading-mode')) return;
        const wrapper = menuItem.closest('.pptx-slide-wrapper');
        const slideCard = wrapper?.querySelector('.pptx-slide-card');
        const menu = menuItem.closest('.slide-plus-menu');
        if (menu) menu.classList.remove('open');
        if (!slideCard) return;

        handleSlideAction(menuItem, wrapper, slideCard);
        return;
      }

      if (!e.target.closest('.slide-quick-action-bar')) {
        document.querySelectorAll('.slide-plus-menu.open').forEach(m => m.classList.remove('open'));
      }
    });

    // Instant placeholder removal and borderless editable text focus on slide interactions
    editor.addEventListener('pointerdown', e => {
      if (document.body.classList.contains('reading-mode')) return;
      if (isPptxDocument()) {
        const slideCard = e.target.closest('.pptx-slide-card');
        if (slideCard) {
          clearSlidePlaceholder(slideCard, false);

          // If clicked inside an editable container or element, ensure contenteditable="true"
          const editableBox = e.target.closest('.slide-nested-card, .slide-freeform-rect, .slide-content-box, .slide-title-box, .pptx-slide-title, .pptx-slide-body, .ppt-free-text');
          if (editableBox) {
            editableBox.contentEditable = 'true';
          }
          // Clicking/double-clicking on slide card canvas is positioned cleanly by DocEditor click-anywhere without creating a text box
          return;
        }
        if (e.target.closest('.slide-quick-action-bar') || e.target.closest('.slide-speaker-notes') || e.target.closest('#pptxSlideSidebar')) {
          return;
        }
        // Clicked outside slide in PPT deck: smoothly position caret inside the active slide directly (no text box)
        const slides = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));
        const curSlide = slides[currentActiveSlideIndex] || slides[0];
        const targetCard = curSlide?.querySelector('.pptx-slide-card') || curSlide;
        if (targetCard) {
          clearSlidePlaceholder(targetCard, true);
          let targetEl = targetCard.querySelector('.slide-content-box, .pptx-slide-body, .slide-title-box, .ppt-free-text, p.ppt-flow-line');
          if (!targetEl) {
            targetEl = document.createElement('p');
            targetEl.className = 'ppt-flow-line';
            targetEl.innerHTML = '<br>';
            targetCard.appendChild(targetEl);
          }
          targetCard.focus();
          const sel = window.getSelection();
          if (sel) {
            const range = document.createRange();
            range.selectNodeContents(targetEl);
            range.collapse(false);
            sel.removeAllRanges();
            sel.addRange(range);
          }
        }
      }
    });

    editor.addEventListener('focusin', e => {
      if (document.body.classList.contains('reading-mode')) return;
      const slideCard = e.target.closest('.pptx-slide-card');
      if (slideCard) {
        clearSlidePlaceholder(slideCard, false);
      }
    });

    editor.addEventListener('beforeinput', e => {
      if (document.body.classList.contains('reading-mode')) {
        e.preventDefault();
        return;
      }
      if (isPptxDocument()) {
        let slideCard = e.target.closest('.pptx-slide-card');
        if (!slideCard) {
          const selNode = window.getSelection()?.anchorNode;
          slideCard = (selNode?.nodeType === Node.TEXT_NODE ? selNode.parentElement : selNode)?.closest?.('.pptx-slide-card');
        }

        if (!slideCard && !e.target.closest('.slide-speaker-notes') && !e.target.closest('input, textarea')) {
          const slides = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));
          const curSlide = slides[currentActiveSlideIndex] || slides[0];
          const targetCard = curSlide?.querySelector('.pptx-slide-card') || curSlide;
          if (targetCard) {
            clearSlidePlaceholder(targetCard, true);
            let targetEl = targetCard.querySelector('.slide-content-box, .pptx-slide-body, .slide-title-box, .ppt-free-text, p.ppt-flow-line');
            if (!targetEl) {
              targetEl = document.createElement('p');
              targetEl.className = 'ppt-flow-line';
              targetEl.innerHTML = '<br>';
              targetCard.appendChild(targetEl);
            }
            targetCard.focus();
            const sel = window.getSelection();
            if (sel) {
              const range = document.createRange();
              range.selectNodeContents(targetEl);
              range.collapse(false);
              sel.removeAllRanges();
              sel.addRange(range);
            }
          }
        }

        if (slideCard) {
          clearSlidePlaceholder(slideCard);
        }
      }
    });

    const getSlideEditBoxes = card => Array.from(card.querySelectorAll(
      '.slide-nested-card, .slide-freeform-rect, .slide-content-box, .slide-title-box, .pptx-slide-title, .pptx-slide-body'
    ));

    const captureSlideFitState = (card, targetNode) => {
      if (!card || isSlideOverflowing(card)) return;
      const elNode = targetNode && targetNode.nodeType === Node.TEXT_NODE ? targetNode.parentElement : targetNode;
      const boxes = getSlideEditBoxes(card);
      const editBox = elNode?.closest?.('.slide-nested-card, .slide-freeform-rect, .slide-content-box, .slide-title-box, .pptx-slide-title, .pptx-slide-body') || card;
      const boxIndex = editBox === card ? -1 : boxes.indexOf(editBox);
      let caretOffset = 0;
      const sel = window.getSelection();
      if (sel && sel.rangeCount && editBox.contains(sel.getRangeAt(0).startContainer)) {
        try {
          const pre = document.createRange();
          pre.selectNodeContents(editBox);
          pre.setEnd(sel.getRangeAt(0).startContainer, sel.getRangeAt(0).startOffset);
          caretOffset = pre.toString().length;
        } catch (_) { }
      }
      card._lastFitState = { boxIndex, html: editBox.innerHTML, caretOffset };
    };

    const restoreSlideFitState = card => {
      const snap = card?._lastFitState;
      if (!snap) return false;
      const boxes = getSlideEditBoxes(card);
      const editBox = snap.boxIndex === -1 ? card : boxes[snap.boxIndex];
      if (!editBox) return false;
      editBox.innerHTML = snap.html;
      try {
        const walker = document.createTreeWalker(editBox, NodeFilter.SHOW_TEXT, null);
        let remaining = snap.caretOffset;
        let last = null;
        let tn;
        while ((tn = walker.nextNode())) {
          last = tn;
          if (remaining <= tn.textContent.length) {
            const r = document.createRange();
            r.setStart(tn, remaining);
            r.collapse(true);
            const s = window.getSelection();
            s?.removeAllRanges();
            s?.addRange(r);
            return true;
          }
          remaining -= tn.textContent.length;
        }
        const r = document.createRange();
        if (last) r.setStart(last, last.textContent.length);
        else r.selectNodeContents(editBox);
        r.collapse(false);
        const s = window.getSelection();
        s?.removeAllRanges();
        s?.addRange(r);
      } catch (_) { }
      return true;
    };

    const isPptxCardEmpty = (card) => {
      if (!card) return true;
      const hasMediaOrWidget = !!card.querySelector(
        'img, svg, canvas, video, audio, table, hr, iframe, .doc-shape-container, .doc-chart-container, .doc-custom-note, .doc-interactive-note, .onenote-sticky-note'
      );
      if (hasMediaOrWidget) return false;
      const hasText = (card.textContent || '').replace(/[\u200B\u00A0\s]/g, '').length > 0;
      if (hasText) return false;
      const hasStructuredBoxes = !!card.querySelector(
        '.slide-title-box, .slide-content-box, .slide-nested-card, .slide-freeform-rect, ul, ol, blockquote'
      );
      return !hasStructuredBoxes;
    };

    const ensurePptxCardCaret = (card) => {
      if (!card) return;
      if (card.childNodes.length === 0 || (card.children.length === 0 && (card.textContent || '').trim() === '')) {
        card.innerHTML = '<p><br></p>';
      }
      const focusNode = card.querySelector('p, div, h1, h2, h3, h4, li') || card;
      try { card.focus({ preventScroll: true }); } catch (_) { }
      const s = window.getSelection();
      if (s) {
        try {
          const r = document.createRange();
          r.setStart(focusNode, 0);
          r.collapse(true);
          s.removeAllRanges();
          s.addRange(r);
        } catch (_) { }
      }
    };

    const isSelectionCoveringWholeCard = (sel, card) => {
      if (!sel || sel.rangeCount === 0 || sel.isCollapsed || !card) return false;
      const r = sel.getRangeAt(0);
      if (r.commonAncestorContainer !== card && !card.contains(r.commonAncestorContainer)) {
        return r.commonAncestorContainer.contains(card);
      }
      if (r.startContainer === card && r.startOffset === 0 &&
        r.endContainer === card && r.endOffset >= card.childNodes.length) {
        return true;
      }
      const norm = (str) => (str || '').replace(/[\u200B\u00A0\s]/g, '');
      const cardNorm = norm(card.textContent);
      const selNorm = norm(sel.toString());
      if (cardNorm.length > 0 && selNorm.length < cardNorm.length) return false;
      const innerEls = Array.from(card.querySelectorAll('.slide-title-box, .slide-content-box, .slide-nested-card, .slide-freeform-rect, img, svg, canvas, table, .doc-shape-container, .doc-chart-container, p, h1, h2, h3, h4'));
      if (innerEls.length === 0) return true;
      return innerEls.every(el => {
        try { return r.intersectsNode(el); } catch (_) { return false; }
      });
    };

    const clearPptxCardContentsSafely = (card) => {
      if (!card) return;
      window.DocFlow.Editor?.saveSnapshot?.(true);
      card.innerHTML = '<p><br></p>';
      card._lastFitState = null;
      ensurePptxCardCaret(card);
      checkSlideOverflow(card, false);
      window.DocFlow.Editor?.notifyChange?.();
      window.DocFlow.Editor?.saveSnapshot?.(true);
      updatePptSidebar();
    };

    const isCaretAtCardBoundary = (sel, card, key) => {
      if (!sel || !sel.rangeCount || !sel.isCollapsed || !card) return false;
      const r = sel.getRangeAt(0);
      if (!card.contains(r.startContainer) && r.startContainer !== card) return false;
      try {
        if (key === 'Backspace') {
          const pre = document.createRange();
          pre.selectNodeContents(card);
          pre.setEnd(r.startContainer, r.startOffset);
          const frag = pre.cloneContents();
          const hasTextBefore = (frag.textContent || '').replace(/[\u200B\u00A0\s]/g, '').length > 0;
          if (hasTextBefore) return false;
          const hasBlocksBefore = !!frag.querySelector('img, svg, canvas, table, hr, br, p, div, h1, h2, h3, h4, li, blockquote');
          // Allow Backspace if the only element before caret is an empty first block while other content follows or block is non-empty
          if (!hasBlocksBefore) return true;
          const curBlock = (r.startContainer.nodeType === Node.TEXT_NODE ? r.startContainer.parentElement : r.startContainer)?.closest?.('p, div, h1, h2, h3, h4, h5, h6, li, blockquote');
          if (curBlock && card.contains(curBlock) && curBlock === card.firstElementChild) {
            return r.startOffset === 0 && (frag.children.length <= 1);
          }
          return false;
        }
        if (key === 'Delete') {
          const post = document.createRange();
          post.selectNodeContents(card);
          post.setStart(r.endContainer, r.endOffset);
          const frag = post.cloneContents();
          const hasTextAfter = (frag.textContent || '').replace(/[\u200B\u00A0\s]/g, '').length > 0;
          if (hasTextAfter) return false;
          return !frag.querySelector('img, svg, canvas, table, hr, div, li');
        }
      } catch (_) { }
      return false;
    };

    editor.addEventListener('cut', e => {
      if (!isPptxDocument() || document.body.classList.contains('reading-mode')) return;
      if (e.target.closest?.('.slide-speaker-notes, input, textarea, .doc-note-body, .excel-note-body, .doc-shape-text-editor, .doc-note-title')) return;
      const sel = window.getSelection();
      if (!sel || !sel.rangeCount || sel.isCollapsed) return;
      const slides = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));
      const activeWrap = e.target.closest?.('.pptx-slide-wrapper') || slides[currentActiveSlideIndex] || slides[0];
      const slideCard = e.target.closest?.('.pptx-slide-card') || activeWrap?.querySelector?.('.pptx-slide-card');
      if (!slideCard) return;
      const anc = sel.getRangeAt(0).commonAncestorContainer;
      const outsideCard = anc !== slideCard && !slideCard.contains(anc);
      if (outsideCard || isSelectionCoveringWholeCard(sel, slideCard) || isPptxCardEmpty(slideCard)) {
        e.preventDefault();
        if (e.clipboardData) {
          e.clipboardData.setData('text/plain', sel.toString());
        }
        if (!isPptxCardEmpty(slideCard)) {
          clearPptxCardContentsSafely(slideCard);
        } else {
          ensurePptxCardCaret(slideCard);
        }
      }
    });

    editor.addEventListener('beforeinput', e => {
      if (isPptxDocument()) {
        const itype = e.inputType || '';
        const isDeleteOrHistory = itype.startsWith('delete') || itype.startsWith('history');
        const sel = window.getSelection();
        const selNode = sel && sel.rangeCount ? sel.getRangeAt(0).startContainer : null;
        const anc = sel && sel.rangeCount ? sel.getRangeAt(0).commonAncestorContainer : null;
        const slideCard = e.target.closest?.('.pptx-slide-card') ||
          (selNode?.nodeType === Node.TEXT_NODE ? selNode.parentElement : selNode)?.closest?.('.pptx-slide-card');
        if (isDeleteOrHistory && !e.target.closest?.('.slide-speaker-notes, input, textarea, .doc-note-body, .excel-note-body, .doc-shape-text-editor, .doc-note-title')) {
          if (itype.startsWith('delete')) {
            if (!slideCard || (anc && anc !== slideCard && !slideCard.contains(anc)) || isPptxCardEmpty(slideCard)) {
              e.preventDefault();
              if (slideCard) ensurePptxCardCaret(slideCard);
              return;
            }
          }
        }
        if (slideCard) {
          if (!isDeleteOrHistory) {
            const hasCollapsed = !sel || !sel.rangeCount || sel.isCollapsed;
            if (isSlideOverflowing(slideCard) && hasCollapsed) {
              e.preventDefault();
              checkSlideOverflow(slideCard, true, true);
              return;
            }
            captureSlideFitState(slideCard, selNode || e.target);
          } else {
            slideCard._lastFitState = null;
          }
        }
      }

      if (e.data && (e.inputType === 'insertText' || e.inputType === 'insertReplacementText')) {
        const sel = window.getSelection();
        if (sel && sel.rangeCount) {
          const range = sel.getRangeAt(0);
          const node = range.startContainer;
          const mark = (node.nodeType === Node.TEXT_NODE ? node.parentElement : node)?.closest?.('.df-comment-highlight');
          if (mark) {
            const isAtEnd = (node.nodeType === Node.TEXT_NODE && range.startOffset >= node.textContent.length && !node.nextSibling) ||
              (node === mark && range.startOffset >= mark.childNodes.length);
            if (isAtEnd) {
              e.preventDefault();
              let nextText = mark.nextSibling;
              if (!nextText || nextText.nodeType !== Node.TEXT_NODE) {
                nextText = document.createTextNode('');
                mark.parentNode.insertBefore(nextText, mark.nextSibling);
              }
              const oldVal = nextText.textContent || '';
              nextText.textContent = e.data + oldVal;
              const newRange = document.createRange();
              newRange.setStart(nextText, e.data.length);
              newRange.collapse(true);
              sel.removeAllRanges();
              sel.addRange(newRange);
              window.DocFlow.Editor?.notifyChange?.();
            }
          }
        }
      }
    });

    editor.addEventListener('keydown', e => {
      let slideCard = e.target.closest('.pptx-slide-card');
      if (!slideCard) {
        const selNode = window.getSelection()?.anchorNode;
        slideCard = (selNode?.nodeType === Node.TEXT_NODE ? selNode.parentElement : selNode)?.closest?.('.pptx-slide-card');
      }

      if (isPptxDocument()) {
        const isInNotesOrForm = !!e.target.closest?.('.slide-speaker-notes, input, textarea, .doc-note-body, .excel-note-body, .doc-shape-text-editor, .doc-note-title');
        if (!isInNotesOrForm && (e.key === 'Backspace' || e.key === 'Delete')) {
          if (document.body.classList.contains('reading-mode')) {
            e.preventDefault();
            e.stopPropagation();
            return;
          }
          const hasSelectedVisual = !!(window.DocFlow?.ImageManager?.getSelectedImage?.() || window.DocFlow?.ImageManager?.getSelectedLine?.());
          const slides = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));
          const curSlide = slides[currentActiveSlideIndex] || slides[0];
          const targetCard = slideCard || curSlide?.querySelector?.('.pptx-slide-card');
          const sel = window.getSelection();

          if (targetCard && !hasSelectedVisual) {
            const anc = sel && sel.rangeCount ? sel.getRangeAt(0).commonAncestorContainer : null;
            const crossesOutsideCard = !!(anc && anc !== targetCard && !targetCard.contains(anc));
            if (crossesOutsideCard || isSelectionCoveringWholeCard(sel, targetCard)) {
              e.preventDefault();
              e.stopPropagation();
              if (!isPptxCardEmpty(targetCard)) {
                clearPptxCardContentsSafely(targetCard);
              } else {
                ensurePptxCardCaret(targetCard);
              }
              return;
            }
            if (isPptxCardEmpty(targetCard) || isCaretAtCardBoundary(sel, targetCard, e.key)) {
              e.preventDefault();
              e.stopPropagation();
              ensurePptxCardCaret(targetCard);
              return;
            }
          } else if (!targetCard) {
            e.preventDefault();
            e.stopPropagation();
            return;
          }
        }

        if (!slideCard && !e.target.closest('.slide-speaker-notes') && !e.target.closest('input, textarea')) {
          const slides = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));
          const curSlide = slides[currentActiveSlideIndex] || slides[0];
          const targetCard = curSlide?.querySelector('.pptx-slide-card') || curSlide;
          if (targetCard) {
            clearSlidePlaceholder(targetCard, true);
            targetCard.focus();
          }
        }
      }

      if (slideCard) {
        clearSlidePlaceholder(slideCard);
      }

      if (e.key === 'Enter') {
        const isPpt = isPptxDocument();
        const activeCard = slideCard || e.target.closest?.('.pptx-slide-card') || (window.getSelection()?.anchorNode?.parentElement?.closest('.pptx-slide-card'));

        if (isPpt || activeCard) {
          if (activeCard && isSlideOverflowing(activeCard)) {
            e.preventDefault();
            e.stopPropagation();
            checkSlideOverflow(activeCard, true, true);
            return;
          }
          if (activeCard) {
            captureSlideFitState(activeCard, window.getSelection()?.anchorNode || e.target);
          }

          const sel = window.getSelection();
          let node = sel && sel.rangeCount ? sel.getRangeAt(0).commonAncestorContainer : null;
          if (node && node.nodeType === Node.TEXT_NODE) node = node.parentElement;
          const insideLi = e.target.closest?.('li') || node?.closest?.('li');

          if (insideLi) {
            setTimeout(() => {
              if (activeCard && isSlideOverflowing(activeCard)) {
                restoreSlideFitState(activeCard);
                checkSlideOverflow(activeCard, true, true);
              } else if (activeCard) {
                checkSlideOverflow(activeCard, false);
              }
            }, 10);
            return;
          }

          e.preventDefault();
          e.stopPropagation();

          let inserted = false;
          try {
            inserted = document.execCommand('insertLineBreak');
          } catch (err) {
            inserted = false;
          }

          if (!inserted && sel && sel.rangeCount) {
            const range = sel.getRangeAt(0);
            range.deleteContents();
            const br = document.createElement('br');
            range.insertNode(br);

            let next = br.nextSibling;
            while (next && next.nodeType === Node.TEXT_NODE && next.textContent.length === 0) {
              const emptyNode = next;
              next = next.nextSibling;
              emptyNode.remove();
            }
            if (!next) {
              const trailingBr = document.createElement('br');
              trailingBr.className = 'trailing-line-break';
              br.parentNode.insertBefore(trailingBr, br.nextSibling);
            }

            const newRange = document.createRange();
            newRange.setStartAfter(br);
            newRange.collapse(true);
            sel.removeAllRanges();
            sel.addRange(newRange);
          }

          if (activeCard && isSlideOverflowing(activeCard) && !manageCurrentSlideFit(activeCard)) {
            restoreSlideFitState(activeCard);
            checkSlideOverflow(activeCard, true, true);
          } else {
            window.DocFlow.Editor?.notifyChange?.();
            if (activeCard) checkSlideOverflow(activeCard, false);
          }
          return;
        }
      } else if (slideCard && e.key && e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
        const sel = window.getSelection();
        const isCollapsed = !sel || !sel.rangeCount || sel.isCollapsed;
        if (isCollapsed && isSlideOverflowing(slideCard) && !manageCurrentSlideFit(slideCard)) {
          e.preventDefault();
          checkSlideOverflow(slideCard, true, true);
          return;
        }
        captureSlideFitState(slideCard, sel?.anchorNode || e.target);
      }
    });

    editor.addEventListener('paste', e => {
      if (window.DocFlow?.ImageManager?.isPasteEventHandled?.(e) || e.defaultPrevented) return;
      if (isPptxDocument()) {
        const slideCard = e.target.closest('.pptx-slide-card');
        if (!slideCard && !e.target.closest('.slide-speaker-notes') && !e.target.closest('input, textarea')) {
          e.preventDefault();
          showToast('Please paste inside the slide boundaries', 'warning');
          return;
        }
        if (slideCard) {
          clearSlidePlaceholder(slideCard);
          const sel = window.getSelection();
          if (isSlideOverflowing(slideCard) && (!sel || !sel.rangeCount || sel.isCollapsed)) {
            e.preventDefault();
            checkSlideOverflow(slideCard, true, true);
            return;
          }
          captureSlideFitState(slideCard, sel?.anchorNode || e.target);
          setTimeout(() => {
            if (isSlideOverflowing(slideCard) && !manageCurrentSlideFit(slideCard)) {
              const reverted = restoreSlideFitState(slideCard);
              checkSlideOverflow(slideCard, true, reverted);
            } else {
              checkSlideOverflow(slideCard, false);
            }
          }, 30);
        }
      }
    });

    editor.addEventListener('input', e => {
      if (isPptxDocument()) {
        const slideCard = e.target.closest('.pptx-slide-card');
        if (slideCard) {
          const itype = e.inputType || '';
          const isDeleteOrHistory = itype.startsWith('delete') || itype.startsWith('history');
          if (!isDeleteOrHistory && isSlideOverflowing(slideCard) && !manageCurrentSlideFit(slideCard)) {
            const reverted = restoreSlideFitState(slideCard);
            checkSlideOverflow(slideCard, true, reverted);
            if (reverted) window.DocFlow.Editor?.notifyChange?.();
          } else {
            checkSlideOverflow(slideCard, false);
          }
          slideCard._lastFitState = null;
        }
      }
    });

    editor.addEventListener('compositionend', e => {
      if (isPptxDocument()) {
        const slideCard = e.target.closest('.pptx-slide-card');
        if (slideCard && isSlideOverflowing(slideCard) && !manageCurrentSlideFit(slideCard)) {
          const reverted = restoreSlideFitState(slideCard);
          checkSlideOverflow(slideCard, true, reverted);
          if (reverted) window.DocFlow.Editor?.notifyChange?.();
        }
        if (slideCard) slideCard._lastFitState = null;
      }
    });

    document.addEventListener('click', e => {
      if (!e.target.closest('.slide-quick-action-bar')) {
        document.querySelectorAll('.slide-plus-menu.open').forEach(m => m.classList.remove('open'));
      }
    });

    // Slide Navigation: User navigates slides by clicking on the slide or thumbnail sidebar.
    // Arrow keys (ArrowUp, ArrowDown, ArrowLeft, ArrowRight) are strictly preserved for text cursor movement in slides.
    document.addEventListener('keydown', e => {
      if (isPptxDocument()) {
        const editor = $('#editor');
        const activeEl = document.activeElement;
        const isInsideEditor = editor && (editor === activeEl || editor.contains(activeEl));
        const isInput = activeEl && (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA');

        // Only handle PageDown / PageUp when focus is completely outside the editor/inputs
        if (!isInsideEditor && !isInput) {
          if (e.key === 'PageDown') {
            e.preventDefault();
            const slides = document.querySelectorAll('#editor .pptx-slide-wrapper');
            if (currentActiveSlideIndex < slides.length - 1) {
              selectPptSlide(currentActiveSlideIndex + 1);
            }
          } else if (e.key === 'PageUp') {
            e.preventDefault();
            if (currentActiveSlideIndex > 0) {
              selectPptSlide(currentActiveSlideIndex - 1);
            }
          }
        }
      }
    });

    // Freeform drag for ALL slide boxes/cards anywhere inside slide card without extra flex gaps
    const startPptBoxDrag = (e, clientX, clientY, isTouch = false) => {
      if (!isTouch && e.detail >= 2) return;

      const box = e.target.closest('.slide-freeform-rect, .slide-nested-card, .slide-title-box, .slide-content-box');
      if (!box || !editor.contains(box)) return;
      const slideCard = box.closest('.pptx-slide-card');
      if (!slideCard) return;

      const isTextNodeClick = e.target.closest('p, h1, h2, h3, h4, h5, h6, li, span, a, input, textarea');
      const rect = box.getBoundingClientRect();
      const borderRim = isTouch ? 14 : 9;
      const isOuterBorder = (clientX - rect.left) <= borderRim || (rect.right - clientX) <= borderRim || (clientY - rect.top) <= borderRim || (rect.bottom - clientY) <= borderRim;

      // Allow drag via Alt+click, outer border rim, or directly on box container outside inner text lines
      if (!e.altKey && !isOuterBorder && isTextNodeClick) return;
      if (!e.altKey && !isOuterBorder) {
        // Also avoid hijacking if clicking in blank area inside box to type text unless already near top/border
        const clickNearHeaderEdge = (clientY - rect.top) <= 14;
        if (!clickNearHeaderEdge) return;
      }

      if (e.cancelable) e.preventDefault();
      e.stopPropagation();

      const cRect = slideCard.getBoundingClientRect();
      // Lock width before converting relative flow box into free absolute positioning
      if (getComputedStyle(box).position !== 'absolute') {
        box.style.width = Math.min(Math.round(rect.width), Math.max(140, slideCard.clientWidth - 32)) + 'px';
        box.style.position = 'absolute';
        box.style.left = Math.round(rect.left - cRect.left) + 'px';
        box.style.top = Math.round(rect.top - cRect.top) + 'px';
        box.style.margin = '0';
      }

      box.setAttribute('data-dragging', 'true');
      const startX = clientX;
      const startY = clientY;
      const startLeft = parseFloat(box.style.left) || 0;
      const startTop = parseFloat(box.style.top) || 0;

      const onMove = ev => {
        const cx = ev.touches && ev.touches[0] ? ev.touches[0].clientX : ev.clientX;
        const cy = ev.touches && ev.touches[0] ? ev.touches[0].clientY : ev.clientY;
        if (cx == null || cy == null) return;
        dragPptSlideElementTo(slideCard, box, startLeft + (cx - startX), startTop + (cy - startY));
      };

      const onEnd = () => {
        box.removeAttribute('data-dragging');
        document.removeEventListener('mousemove', onMove);
        document.removeEventListener('mouseup', onEnd);
        document.removeEventListener('touchmove', onMove);
        document.removeEventListener('touchend', onEnd);
        window.DocFlow.Editor?.notifyChange();
        window.DocFlow.Editor?.saveSnapshot?.(true);
      };

      document.addEventListener('mousemove', onMove);
      document.addEventListener('mouseup', onEnd);
      document.addEventListener('touchmove', onMove, { passive: true });
      document.addEventListener('touchend', onEnd);
    };

    editor.addEventListener('mousedown', e => startPptBoxDrag(e, e.clientX, e.clientY, false));
    editor.addEventListener('touchstart', e => {
      if (e.touches && e.touches[0]) startPptBoxDrag(e, e.touches[0].clientX, e.touches[0].clientY, true);
    }, { passive: false });

    // Collapsible mobile PowerPoint slide strip & keyboard-aware slide focus
    const setPptSidebarCollapsed = collapsed => {
      const sidebar = $('#pptxSlideSidebar');
      const collapseBtn = $('#pptxSidebarCollapseBtn');
      if (!sidebar) return;
      const shouldCollapse = Boolean(collapsed) && window.innerWidth <= 768;
      sidebar.classList.toggle('mobile-collapsed', shouldCollapse);
      if (collapseBtn) {
        collapseBtn.setAttribute('aria-expanded', String(!shouldCollapse));
        collapseBtn.title = shouldCollapse ? 'Expand Slides' : 'Collapse Slides';
        const icon = collapseBtn.querySelector('i');
        if (icon) {
          icon.className = shouldCollapse ? 'fas fa-chevron-down' : 'fas fa-chevron-up';
        }
      }
    };

    const pptSidebarCollapseBtn = $('#pptxSidebarCollapseBtn');
    if (pptSidebarCollapseBtn) {
      pptSidebarCollapseBtn.addEventListener('click', e => {
        e.preventDefault();
        e.stopPropagation();
        const sidebar = $('#pptxSlideSidebar');
        if (!sidebar) return;
        setPptSidebarCollapsed(!sidebar.classList.contains('mobile-collapsed'));
      });
    }

    const collapseSidebarForSlideEdit = target => {
      if (!isPptxDocument() || window.innerWidth > 768) return;
      if (!target || target.closest('.slide-quick-action-btn, .slide-plus-action-btn, .slide-plus-menu')) return;
      if (target.closest('.pptx-slide-card, .slide-speaker-notes')) {
        setPptSidebarCollapsed(true);
      }
    };

    editor.addEventListener('focusin', e => {
      collapseSidebarForSlideEdit(e.target);
    });

    editor.addEventListener('input', e => {
      collapseSidebarForSlideEdit(e.target);
    });

    const handlePptxMobileViewport = () => {
      if (!isPptxDocument()) return;
      if (window.innerWidth > 768) {
        setPptSidebarCollapsed(false);
        return;
      }
      const activeEl = document.activeElement;
      if (activeEl && activeEl.closest && activeEl.closest('#editor .pptx-slide-card')) {
        setPptSidebarCollapsed(true);
        requestAnimationFrame(() => {
          try {
            activeEl.scrollIntoView({ block: 'nearest', inline: 'nearest' });
          } catch (_) { }
        });
      }
    };
    window.addEventListener('resize', handlePptxMobileViewport);
    if (window.visualViewport) {
      window.visualViewport.addEventListener('resize', handlePptxMobileViewport);
    }

    // Add Slide button on PPT Sidebar (Issue 1: Shows dropdown safely on top of editor)
    const pptSidebarAddBtn = $('#pptxSidebarAddBtn');
    const pptSidebarAddPopover = $('#pptxSidebarAddPopover');
    if (pptSidebarAddBtn) {
      pptSidebarAddBtn.addEventListener('click', e => {
        e.preventDefault();
        e.stopPropagation();
        if (document.body.classList.contains('reading-mode')) {
          showToast('Slide adding is disabled in Read Mode', 'info');
          return;
        }
        if (pptSidebarAddPopover) {
          if (pptSidebarAddPopover.classList.contains('show')) {
            pptSidebarAddPopover.classList.remove('show');
          } else {
            if (window.DocFlow?.UI?.positionPopover) {
              window.DocFlow.UI.positionPopover(pptSidebarAddBtn, pptSidebarAddPopover);
            } else {
              pptSidebarAddPopover.classList.add('show');
            }
          }
        } else {
          insertPptSlide(false);
        }
      });
    }

    $$('#pptxSidebarAddPopover .spacing-opt-item[data-ppt-layout]').forEach(item => {
      item.addEventListener('click', e => {
        e.stopPropagation();
        if (document.body.classList.contains('reading-mode')) return;
        const layout = item.dataset.pptLayout || 'blank';
        insertPptSlide(false, layout);
        pptSidebarAddPopover?.classList.remove('show');
      });
    });

    // Directly click slide inside editor to activate it and select its thumbnail
    editor.addEventListener('click', e => {
      const wrapper = e.target.closest('.pptx-slide-wrapper');
      if (wrapper && !e.target.closest('.slide-plus-action-btn, .slide-plus-menu')) {
        collapseSidebarForSlideEdit(e.target);
        const allWrappers = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));
        const idx = allWrappers.indexOf(wrapper);
        if (idx !== -1 && idx !== currentActiveSlideIndex) {
          selectPptSlide(idx);
        }
      }
    });
  }

  function handleSlideAction(item, wrapper, slideCard) {
    if (document.body.classList.contains('reading-mode')) {
      showToast('Slide editing is disabled in Read Mode', 'info');
      return;
    }
    slideCard.querySelector('.slide-placeholder-text')?.remove();

    const action = item.dataset.action;
    const shape = item.dataset.shape;

    if (action === 'textbox' || action === 'text') {
      const boxW = Math.min(340, Math.max(180, (slideCard.clientWidth || 720) - 48));
      const newBox = document.createElement('div');
      newBox.className = 'slide-content-box pptx-slide-body';
      newBox.contentEditable = 'true';
      newBox.style.cssText = `font-size:18px;color:var(--text-primary);width:${boxW}px;min-height:42px;margin:0;padding:8px 12px;outline:none;border:1.5px dashed var(--accent, #0284c7);border-radius:6px;background:transparent;box-sizing:border-box;`;
      newBox.innerHTML = '<p style="margin:0;">Click to edit text...</p>';
      placePptSlideElement(slideCard, newBox, { defaultW: boxW, defaultH: 48 });
      newBox.focus();
      const range = document.createRange();
      range.selectNodeContents(newBox);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
      window.DocFlow.Editor?.notifyChange();
      showToast('Text box added to slide (drag border or Alt+drag to arrange)', 'success');
    } else if (action === 'rect') {
      const rectW = Math.min(280, Math.max(160, (slideCard.clientWidth || 720) - 48));
      const newRect = document.createElement('div');
      newRect.className = 'slide-freeform-rect';
      newRect.contentEditable = 'true';
      newRect.style.cssText = `border:1.5px dashed var(--accent, #ea580c);border-radius:8px;padding:14px 16px;margin:0;width:${rectW}px;background:var(--bg-tertiary);min-height:54px;box-sizing:border-box;`;
      newRect.textContent = 'Rectangle Box (Click to edit text)';
      placePptSlideElement(slideCard, newRect, { defaultW: rectW, defaultH: 64 });
      newRect.focus();
      const range = document.createRange();
      range.selectNodeContents(newRect);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
      window.DocFlow.Editor?.notifyChange();
      showToast('Rectangle added to slide', 'success');
    } else if (action === 'nested-rect') {
      const cardW = Math.min(290, Math.max(170, (slideCard.clientWidth || 720) - 48));
      const newCard = document.createElement('div');
      newCard.className = 'slide-nested-card';
      newCard.contentEditable = 'true';
      newCard.style.cssText = `border:1px solid var(--border);border-radius:8px;padding:14px 16px;margin:0;width:${cardW}px;background:var(--bg-primary);box-shadow:var(--shadow-sm);box-sizing:border-box;`;
      newCard.innerHTML = '<h4 style="margin:0 0 6px;color:var(--text-primary);font-size:16px;">Nested Card Title</h4><p style="margin:0;color:var(--text-secondary);font-size:14px;">Nested card content...</p>';
      placePptSlideElement(slideCard, newCard, { defaultW: cardW, defaultH: 88 });
      newCard.focus();
      const range = document.createRange();
      range.selectNodeContents(newCard);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
      window.DocFlow.Editor?.notifyChange();
      showToast('Nested Card added to slide', 'success');
    } else if (action === 'bullets') {
      const bulletsHtml = `<ul style="margin:8px 0 8px 24px;color:var(--text-primary);font-size:15px;line-height:1.6;"><li contenteditable="true">Presentation Key Point 1</li><li contenteditable="true">Presentation Key Point 2</li><li contenteditable="true">Presentation Key Point 3</li></ul>`;
      slideCard.insertAdjacentHTML('beforeend', bulletsHtml);
      window.DocFlow.Editor?.notifyChange();
      showToast('Bullet points added to slide', 'success');
    } else if (shape) {
      const fill = '#ea580c';
      const stroke = '#c2410c';
      const svg = window.DocFlow.ImageManager?.getShapeSvg ? window.DocFlow.ImageManager.getShapeSvg(shape, fill, stroke, 2, 100) : '';
      const inserted = document.createElement('div');
      inserted.className = 'doc-shape-container';
      inserted.setAttribute('contenteditable', 'false');
      inserted.style.cssText = 'display:inline-block;width:100px;height:100px;margin:0;cursor:move;';
      inserted.innerHTML = svg;
      placePptSlideElement(slideCard, inserted, { defaultW: 100, defaultH: 100 });
      window.DocFlow.ImageManager?.attachShapeListeners(inserted);
      window.DocFlow.ImageManager?.selectImage(inserted);
      window.DocFlow.Editor?.notifyChange();
      showToast(`Shape (${shape}) added to slide`, 'success');
    } else if (action === 'layout-title-box') {
      slideCard.innerHTML = `
        <div class="slide-title-box" contenteditable="true" style="font-size:26px;font-weight:700;color:var(--text-primary);border:1.5px dashed var(--border);border-radius:6px;padding:12px 16px;margin-bottom:18px;min-height:50px;">Click to add Title</div>
        <div class="slide-content-box" contenteditable="true" style="font-size:16px;line-height:1.6;color:var(--text-secondary);border:1.5px dashed var(--border);border-radius:6px;padding:16px;min-height:180px;">Click to add text, bullet points, or paste content...</div>
        <p><br></p>`;
      window.DocFlow.Editor?.notifyChange();
      updatePptSidebar();
      showToast('Title & Box layout applied', 'success');
    } else if (action === 'layout-blank') {
      slideCard.innerHTML = '<p><br></p>';
      window.DocFlow.Editor?.notifyChange();
      updatePptSidebar();
      showToast('Blank canvas applied', 'info');
    } else if (action === 'layout-split') {
      slideCard.innerHTML = `<div style="display:grid;grid-template-columns:1fr 1fr;gap:20px;margin:12px 0;min-height:220px;"><div class="slide-freeform-rect" contenteditable="true" style="border:1.5px dashed var(--border);border-radius:8px;padding:16px;"><h4>Left Column</h4><p>Click to edit...</p></div><div class="slide-freeform-rect" contenteditable="true" style="border:1.5px dashed var(--border);border-radius:8px;padding:16px;"><h4>Right Column</h4><p>Click to edit...</p></div></div><p><br></p>`;
      window.DocFlow.Editor?.notifyChange();
      updatePptSidebar();
      showToast('2-Column split layout applied', 'success');
    } else if (action === 'layout-cards') {
      slideCard.innerHTML = `<div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:16px;margin:12px 0;min-height:180px;"><div class="slide-nested-card" contenteditable="true" style="border:1px solid var(--border);border-radius:8px;padding:14px;"><h4>Card 1</h4><p>Details...</p></div><div class="slide-nested-card" contenteditable="true" style="border:1px solid var(--border);border-radius:8px;padding:14px;"><h4>Card 2</h4><p>Details...</p></div><div class="slide-nested-card" contenteditable="true" style="border:1px solid var(--border);border-radius:8px;padding:14px;"><h4>Card 3</h4><p>Details...</p></div></div><p><br></p>`;
      window.DocFlow.Editor?.notifyChange();
      updatePptSidebar();
      showToast('3-Card grid layout applied', 'success');
    } else if (action === 'bg-image') {
      $('#pptBgFileInput')?.click();
    } else if (action === 'add-next-slide') {
      wrapper.insertAdjacentHTML('afterend', createEmptySlideHtml());
      window.DocFlow.Editor?.notifyChange();
      updatePptSidebar();
      selectPptSlide(currentActiveSlideIndex + 1);
      showToast('New Presentation Slide added below', 'success');
    }
  }

  // ==========================================================================
  // Excel Toolbar Actions (Issue 7)
  // ==========================================================================
  function insertExcelSheetTable(rows = 6, cols = 5) {
    let colHeaders = '';
    for (let c = 0; c < cols; c++) {
      colHeaders += `<th style="background:var(--bg-tertiary);border:1px solid var(--border);padding:6px 10px;font-size:12px;font-weight:700;text-align:center;">${String.fromCharCode(65 + c)}</th>`;
    }
    let bodyRows = '';
    for (let r = 1; r <= rows; r++) {
      let cells = `<td style="background:var(--bg-tertiary);border:1px solid var(--border);padding:4px 8px;font-size:11px;font-weight:700;text-align:center;user-select:none;">${r}</td>`;
      for (let c = 0; c < cols; c++) {
        cells += `<td style="border:1px solid var(--border);padding:6px 10px;min-width:60px;min-height:22px;" contenteditable="true"></td>`;
      }
      bodyRows += `<tr>${cells}</tr>`;
    }
    const tableHtml = `
      <div class="excel-table-container" style="overflow-x:auto;margin:16px 0;">
        <table class="df-excel-table" style="border-collapse:collapse;width:100%;min-width:400px;background:var(--bg-primary);border:1px solid var(--border);">
          <thead><tr><th style="background:var(--bg-tertiary);border:1px solid var(--border);width:36px;">#</th>${colHeaders}</tr></thead>
          <tbody>${bodyRows}</tbody>
        </table>
      </div><p><br></p>`;
    window.DocFlow.Editor?.insertHtmlAtCursor(tableHtml);
    window.DocFlow.Editor?.notifyChange();
    showToast('Spreadsheet Table inserted', 'success');
  }

  function getActiveTableCell() {
    const isExcelDoc = document.body.dataset.mode === 'excel' || !!document.querySelector('#editor .excel-spreadsheet-container');
    const sel = window.getSelection();
    let currentCell = null;
    let nodeInsideEditor = null;

    if (sel && sel.rangeCount) {
      let node = sel.getRangeAt(0).commonAncestorContainer;
      if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;
      if (node && document.getElementById('editor')?.contains(node)) {
        nodeInsideEditor = node;
        currentCell = node.closest('td, th');
      }
    }
    if (!nodeInsideEditor && window.DocFlow?.Editor?.getSavedSelection) {
      const saved = window.DocFlow.Editor.getSavedSelection();
      if (saved) {
        let node = saved.commonAncestorContainer;
        if (node && node.nodeType === Node.TEXT_NODE) node = node.parentElement;
        if (node && document.getElementById('editor')?.contains(node)) {
          nodeInsideEditor = node;
          currentCell = node.closest('td, th');
        }
      }
    }
    if (currentCell) {
      if (currentCell.tagName === 'TD') window._activeExcelCell = currentCell;
      return currentCell;
    }
    // If user selection/focus/caret is inside the editor text outside of any cell, user is definitely OUTSIDE table!
    if (nodeInsideEditor && !nodeInsideEditor.closest('td, th')) {
      window._activeExcelCell = null;
      return null;
    }
    // In dedicated Excel spreadsheet mode only (full spreadsheet document where no text exists outside):
    if (isExcelDoc && document.body.dataset.mode === 'excel') {
      if (window._activeExcelCell && document.body.contains(window._activeExcelCell)) {
        return window._activeExcelCell;
      }
      const selected = document.querySelector('.excel-spreadsheet-container td.excel-cell-selected');
      if (selected) {
        window._activeExcelCell = selected;
        return selected;
      }
      const firstCell = document.querySelector('.excel-spreadsheet-container tbody td');
      if (firstCell) {
        window._activeExcelCell = firstCell;
        return firstCell;
      }
    }
    return null;
  }

  function getExcelColLetter(index) {
    let letter = '';
    let temp = index;
    while (temp >= 0) {
      letter = String.fromCharCode((temp % 26) + 65) + letter;
      temp = Math.floor(temp / 26) - 1;
    }
    return letter;
  }

  function renumberExcelTable(table) {
    if (!table) return;
    const theadTr = table.querySelector('thead tr');
    if (theadTr) {
      const ths = Array.from(theadTr.children);
      let colIdx = 0;
      ths.forEach((th, idx) => {
        if (th.classList.contains('excel-corner') || idx === 0) {
          th.textContent = '';
        } else {
          const letter = getExcelColLetter(colIdx);
          th.textContent = letter;
          th.dataset.col = colIdx;
          colIdx++;
        }
      });
    }

    const tbody = table.querySelector('tbody') || table;
    const rows = Array.from(tbody.querySelectorAll('tr'));
    rows.forEach((tr, rIdx) => {
      const rowHdr = tr.querySelector('.excel-row-hdr') || (tr.firstElementChild && tr.firstElementChild.tagName === 'TH' ? tr.firstElementChild : null);
      if (rowHdr) {
        rowHdr.textContent = rIdx + 1;
        rowHdr.dataset.row = rIdx + 1;
      }
      const dataCells = Array.from(tr.querySelectorAll('td'));
      dataCells.forEach((td, cIdx) => {
        const coord = `${getExcelColLetter(cIdx)}${rIdx + 1}`;
        td.dataset.coord = coord;
      });
    });
    updateExcelChartPositions(table.closest('.excel-spreadsheet-container'));
  }

  function restoreCellFocus(preferredCell) {
    setTimeout(() => {
      const table = document.querySelector('.excel-grid-table') || document.querySelector('#editor table');
      if (!table) return;
      let target = preferredCell;
      if (!target || !document.body.contains(target) || target.tagName !== 'TD') {
        target = table.querySelector('td.excel-cell-selected') || table.querySelector('tbody tr td') || window._activeExcelCell;
      }
      if (target && document.body.contains(target)) {
        target.focus();
        window._activeExcelCell = target;
        const coordBox = document.querySelector('.excel-coord-box');
        if (coordBox && target.dataset.coord) {
          coordBox.value = target.dataset.coord;
        }
      }
    }, 20);
  }

  function handleExcelTableAction(action) {
    if (!requireExcelExtensionAction()) return;
    const cell = getActiveTableCell();
    const table = cell ? cell.closest('.excel-grid-table, table') : document.querySelector('.excel-grid-table');
    if (!table) {
      if (action === 'insert-grid') insertExcelSheetTable();
      else showToast('Click inside a spreadsheet table first', 'info');
      return;
    }

    const theadTr = table.querySelector('thead tr');
    const tbody = table.querySelector('tbody') || table;

    if (action === 'add-row-below' || action === 'add-row-above') {
      window.DocFlow.Editor?.saveSnapshot?.();
      const targetRow = cell ? cell.closest('tr') : tbody.querySelector('tr:last-child');
      if (targetRow) {
        const newRow = document.createElement('tr');
        const rowHdr = document.createElement('th');
        rowHdr.className = 'excel-row-hdr';
        rowHdr.contentEditable = 'false';
        newRow.appendChild(rowHdr);

        const colCount = theadTr ? theadTr.querySelectorAll('th:not(.excel-corner)').length : targetRow.querySelectorAll('td').length;
        for (let c = 0; c < Math.max(1, colCount); c++) {
          const td = document.createElement('td');
          td.contentEditable = 'true';
          newRow.appendChild(td);
        }

        if (action === 'add-row-above') {
          targetRow.insertAdjacentElement('beforebegin', newRow);
        } else {
          targetRow.insertAdjacentElement('afterend', newRow);
        }

        renumberExcelTable(table);
        setupExcelInteractions();
        window.DocFlow.Editor?.notifyChange();
        showToast('Row inserted', 'success');
        restoreCellFocus(newRow.querySelector('td'));
      }
    } else if (action === 'delete-row') {
      window.DocFlow.Editor?.saveSnapshot?.();
      const selectedRows = Array.from(table.querySelectorAll('tr.excel-row-selected'));
      let fallbackCell = null;
      if (selectedRows.length > 0) {
        const lastRow = selectedRows[selectedRows.length - 1];
        const nextRow = lastRow.nextElementSibling || selectedRows[0].previousElementSibling;
        fallbackCell = nextRow?.querySelector('td');
        selectedRows.forEach(r => r.remove());
        renumberExcelTable(table);
        window.DocFlow.Editor?.notifyChange();
        showToast(`Deleted ${selectedRows.length} row(s)`, 'success');
      } else {
        const row = cell?.closest('tr');
        if (row && tbody.querySelectorAll('tr').length > 1) {
          const adjacent = row.nextElementSibling || row.previousElementSibling;
          const cIdx = cell ? cell.cellIndex : 1;
          fallbackCell = adjacent ? (adjacent.children[cIdx] || adjacent.querySelector('td')) : null;
          row.remove();
          renumberExcelTable(table);
          window.DocFlow.Editor?.notifyChange();
          showToast('Row deleted', 'info');
        } else {
          showToast('Table must have at least one row', 'warning');
          fallbackCell = cell;
        }
      }
      setupExcelInteractions();
      restoreCellFocus(fallbackCell);
    } else if (action === 'add-col-right' || action === 'add-col-left') {
      window.DocFlow.Editor?.saveSnapshot?.();
      const colIdx = cell ? (cell.cellIndex - 1) : 0;
      const insertIdx = action === 'add-col-left' ? Math.max(0, colIdx) : (colIdx + 1);

      if (theadTr) {
        const targetTh = theadTr.children[insertIdx + 1];
        const newTh = document.createElement('th');
        newTh.className = 'excel-col-hdr';
        newTh.contentEditable = 'false';
        if (targetTh) theadTr.insertBefore(newTh, targetTh);
        else theadTr.appendChild(newTh);
      }

      Array.from(tbody.querySelectorAll('tr')).forEach(r => {
        const targetTd = r.children[insertIdx + 1];
        const newTd = document.createElement('td');
        newTd.contentEditable = 'true';
        if (targetTd) r.insertBefore(newTd, targetTd);
        else r.appendChild(newTd);
      });

      renumberExcelTable(table);
      setupExcelInteractions();
      window.DocFlow.Editor?.notifyChange();
      showToast('Column inserted', 'success');
      restoreCellFocus(tbody.querySelector('tr')?.children[insertIdx + 1]);
    } else if (action === 'delete-col') {
      window.DocFlow.Editor?.saveSnapshot?.();
      const selectedColHeaders = Array.from(table.querySelectorAll('th.excel-col-selected'));
      let fallbackCell = null;
      if (selectedColHeaders.length > 0) {
        const colIndices = selectedColHeaders.map(th => Array.from(th.parentElement.children).indexOf(th)).filter(idx => idx > 0);
        colIndices.sort((a, b) => b - a);

        const firstCol = Math.min(...colIndices);
        const adjacentColIdx = Math.max(1, firstCol - 1);
        const sampleRow = tbody.querySelector('tr');
        fallbackCell = sampleRow?.children[adjacentColIdx];

        colIndices.forEach(idx => {
          if (theadTr && theadTr.children[idx]) theadTr.children[idx].remove();
          Array.from(tbody.querySelectorAll('tr')).forEach(r => {
            if (r.children[idx]) r.children[idx].remove();
          });
        });

        renumberExcelTable(table);
        window.DocFlow.Editor?.notifyChange();
        showToast(`Deleted ${colIndices.length} column(s)`, 'success');
      } else if (cell) {
        const cellColIdx = cell.cellIndex;
        if (cellColIdx > 0 && Array.from(tbody.querySelectorAll('tr'))[0]?.children.length > 2) {
          const targetColIdx = Math.max(1, cellColIdx - 1);
          const sampleRow = cell.closest('tr') || tbody.querySelector('tr');
          fallbackCell = sampleRow?.children[targetColIdx];

          if (theadTr && theadTr.children[cellColIdx]) theadTr.children[cellColIdx].remove();
          Array.from(tbody.querySelectorAll('tr')).forEach(r => {
            if (r.children[cellColIdx]) r.children[cellColIdx].remove();
          });
          renumberExcelTable(table);
          window.DocFlow.Editor?.notifyChange();
          showToast('Column deleted', 'info');
        } else {
          showToast('Table must have at least one column', 'warning');
          fallbackCell = cell;
        }
      }
      setupExcelInteractions();
      restoreCellFocus(fallbackCell);
    } else if (action === 'merge') {
      const selectedCells = Array.from(table.querySelectorAll('td.excel-cell-selected'));
      if (selectedCells.length < 2) {
        showToast('Please select at least 2 cells, a row, or a column to merge', 'warning');
        restoreCellFocus(cell);
        return;
      }
      window.DocFlow.Editor?.saveSnapshot?.();
      const firstCell = selectedCells[0];
      const combinedText = selectedCells.map(c => c.textContent.trim()).filter(Boolean).join(' ');
      firstCell.textContent = combinedText;

      const minRow = Math.min(...selectedCells.map(c => c.closest('tr').rowIndex));
      const maxRow = Math.max(...selectedCells.map(c => c.closest('tr').rowIndex));
      const minCol = Math.min(...selectedCells.map(c => c.cellIndex));
      const maxCol = Math.max(...selectedCells.map(c => c.cellIndex));

      firstCell.colSpan = Math.max(1, maxCol - minCol + 1);
      firstCell.rowSpan = Math.max(1, maxRow - minRow + 1);
      firstCell.style.textAlign = 'center';

      selectedCells.slice(1).forEach(c => c.remove());
      table.querySelectorAll('td.excel-cell-selected').forEach(c => c.classList.remove('excel-cell-selected'));
      firstCell.classList.add('excel-cell-selected');

      renumberExcelTable(table);
      setupExcelInteractions();
      window.DocFlow.Editor?.notifyChange();
      showToast(`Merged ${selectedCells.length} cells`, 'success');
      restoreCellFocus(firstCell);
    } else if (action === 'unmerge') {
      window.DocFlow.Editor?.saveSnapshot?.();
      const targetCell = (cell && (cell.colSpan > 1 || cell.rowSpan > 1)) ? cell : table.querySelector('td[colspan], td[rowspan]');
      if (targetCell && ((targetCell.colSpan && targetCell.colSpan > 1) || (targetCell.rowSpan && targetCell.rowSpan > 1))) {
        const cSpan = targetCell.colSpan || 1;
        const rSpan = targetCell.rowSpan || 1;
        targetCell.colSpan = 1;
        targetCell.rowSpan = 1;

        for (let i = 1; i < cSpan; i++) {
          const newTd = document.createElement('td');
          newTd.contentEditable = 'true';
          targetCell.insertAdjacentElement('afterend', newTd);
        }

        if (rSpan > 1) {
          const tr = targetCell.closest('tr');
          let nextTr = tr.nextElementSibling;
          for (let r = 1; r < rSpan && nextTr; r++) {
            for (let c = 0; c < cSpan; c++) {
              const newTd = document.createElement('td');
              newTd.contentEditable = 'true';
              nextTr.appendChild(newTd);
            }
            nextTr = nextTr.nextElementSibling;
          }
        }

        renumberExcelTable(table);
        setupExcelInteractions();
        window.DocFlow.Editor?.notifyChange();
        showToast('Cell split into individual cells', 'success');
        restoreCellFocus(targetCell);
      } else {
        showToast('Active cell is not merged', 'info');
        restoreCellFocus(cell);
      }
    }
  }


  // Formula Coordinate Parsers & Evaluation Engine (Problem 1.7 & 1.8)
  function parseExcelCoord(str) {
    if (!str) return null;
    const m = str.trim().toUpperCase().match(/^([A-Z]+)(\d+)$/);
    if (!m) return null;
    let colIdx = 0;
    for (let i = 0; i < m[1].length; i++) {
      colIdx = colIdx * 26 + (m[1].charCodeAt(i) - 64);
    }
    return { col: colIdx - 1, row: parseInt(m[2], 10), colStr: m[1] };
  }

  function getExcelCellRawValue(table, coordStr) {
    if (!table || !coordStr) return 0;
    const cleanCoord = coordStr.trim().toUpperCase();
    const target = table.querySelector(`td[data-coord="${cleanCoord}"]`);
    if (target) {
      const txt = target.textContent.trim();
      const num = parseFloat(txt.replace(/[^0-9.-]/g, ''));
      return isNaN(num) ? txt : num;
    }
    const parsed = parseExcelCoord(cleanCoord);
    if (parsed && table.rows[parsed.row]) {
      const td = table.rows[parsed.row].cells[parsed.col + 1];
      if (td) {
        const txt = td.textContent.trim();
        const num = parseFloat(txt.replace(/[^0-9.-]/g, ''));
        return isNaN(num) ? txt : num;
      }
    }
    return 0;
  }

  function getExcelRangeValuesList(table, startCoord, endCoord) {
    const pStart = parseExcelCoord(startCoord);
    const pEnd = parseExcelCoord(endCoord);
    if (!pStart || !pEnd || !table) return [];
    const minCol = Math.min(pStart.col, pEnd.col);
    const maxCol = Math.max(pStart.col, pEnd.col);
    const minRow = Math.min(pStart.row, pEnd.row);
    const maxRow = Math.max(pStart.row, pEnd.row);

    const values = [];
    for (let r = minRow; r <= maxRow; r++) {
      for (let c = minCol; c <= maxCol; c++) {
        const colLetter = getExcelColLetter(c);
        const coord = `${colLetter}${r}`;
        values.push(getExcelCellRawValue(table, coord));
      }
    }
    return values;
  }

  function evaluateFormulaExpression(expr, table) {
    if (!expr) return '';
    expr = expr.trim();
    if (expr.startsWith('=')) expr = expr.substring(1).trim();

    // Check function calls: e.g. SUM(A1:B5), AVERAGE(A1:A5), SQRT(A1), etc.
    const fnMatch = expr.match(/^([A-Z]+)\s*\((.*)\)$/i);
    if (fnMatch) {
      const fnName = fnMatch[1].toUpperCase();
      const argsStr = fnMatch[2].trim();
      let values = [];

      if (argsStr.includes(':')) {
        const parts = argsStr.split(':');
        if (parts.length === 2) {
          values = getExcelRangeValuesList(table, parts[0].trim(), parts[1].trim());
        }
      } else if (argsStr.length > 0) {
        const args = argsStr.split(',').map(s => s.trim());
        args.forEach(a => {
          if (/^[A-Z]+\d+$/i.test(a)) {
            values.push(getExcelCellRawValue(table, a));
          } else {
            const num = parseFloat(a);
            values.push(isNaN(num) ? a : num);
          }
        });
      }

      const nums = values.map(v => typeof v === 'number' ? v : parseFloat(String(v).replace(/[^0-9.-]/g, ''))).filter(v => !isNaN(v));

      switch (fnName) {
        case 'SUM':
          return nums.reduce((a, b) => a + b, 0);
        case 'AVERAGE':
          return nums.length ? Number((nums.reduce((a, b) => a + b, 0) / nums.length).toFixed(2)) : 0;
        case 'COUNT':
          return nums.length;
        case 'MAX':
          return nums.length ? Math.max(...nums) : 0;
        case 'MIN':
          return nums.length ? Math.min(...nums) : 0;
        case 'PRODUCT':
          return nums.length ? nums.reduce((a, b) => a * b, 1) : 0;
        case 'ROUND': {
          const val = nums[0] !== undefined ? nums[0] : 0;
          const dec = nums[1] !== undefined ? nums[1] : 0;
          const factor = Math.pow(10, dec);
          return Math.round(val * factor) / factor;
        }
        case 'SQRT':
          return nums.length && nums[0] >= 0 ? Number(Math.sqrt(nums[0]).toFixed(4)) : 0;
        case 'ABS':
          return nums.length ? Math.abs(nums[0]) : 0;
        case 'POWER':
          return nums.length >= 2 ? Math.pow(nums[0], nums[1]) : (nums[0] || 0);
        case 'LOG':
          return nums.length && nums[0] > 0 ? Number(Math.log10(nums[0]).toFixed(4)) : 0;
        case 'LN':
          return nums.length && nums[0] > 0 ? Number(Math.log(nums[0]).toFixed(4)) : 0;
        case 'EXP':
          return nums.length ? Number(Math.exp(nums[0]).toFixed(4)) : 0;
        case 'SIN':
          return nums.length ? Number(Math.sin((nums[0] * Math.PI) / 180).toFixed(4)) : 0;
        case 'COS':
          return nums.length ? Number(Math.cos((nums[0] * Math.PI) / 180).toFixed(4)) : 0;
        case 'TAN':
          return nums.length ? Number(Math.tan((nums[0] * Math.PI) / 180).toFixed(4)) : 0;
        case 'PI':
          return Number(Math.PI.toFixed(5));
        case 'MEDIAN': {
          if (!nums.length) return 0;
          const sorted = [...nums].sort((a, b) => a - b);
          const mid = Math.floor(sorted.length / 2);
          return sorted.length % 2 !== 0 ? sorted[mid] : Number(((sorted[mid - 1] + sorted[mid]) / 2).toFixed(2));
        }
        case 'CEILING':
          return nums.length ? Math.ceil(nums[0]) : 0;
        case 'FLOOR':
          return nums.length ? Math.floor(nums[0]) : 0;
        case 'INT':
          return nums.length ? Math.floor(nums[0]) : 0;
        case 'MOD':
          return nums.length >= 2 && nums[1] !== 0 ? nums[0] % nums[1] : 0;
        case 'CONCAT':
          return values.join(' ');
        case 'UPPER':
          return values.join(' ').toUpperCase();
        case 'LOWER':
          return values.join(' ').toLowerCase();
        default:
          return nums.length ? nums.reduce((a, b) => a + b, 0) : 0;
      }
    }

    // Direct math expressions with cell references (e.g. A1 + B1 * 2)
    let mathExpr = expr.replace(/[A-Z]+\d+/gi, match => {
      const v = getExcelCellRawValue(table, match);
      const n = parseFloat(String(v).replace(/[^0-9.-]/g, ''));
      return isNaN(n) ? 0 : n;
    });

    if (/^[\d\s+\-*/().%^]+$/.test(mathExpr)) {
      try {
        mathExpr = mathExpr.replace(/\^/g, '**');
        // eslint-disable-next-line no-eval
        const res = Function(`'use strict'; return (${mathExpr})`)();
        if (typeof res === 'number') {
          return Number.isInteger(res) ? res : Number(res.toFixed(4));
        }
        return res;
      } catch (e) {
        return expr;
      }
    }

    return expr;
  }

  function applyExcelFormula(funcName) {
    let cell = getActiveTableCell();
    const table = cell ? cell.closest('table') : (document.querySelector('.excel-grid-table') || document.querySelector('#editor table'));
    if (!table) {
      showToast('Click a spreadsheet cell to calculate formula', 'info');
      return;
    }
    if (!cell) {
      cell = table.querySelector('td.excel-cell-selected') || table.querySelector('tbody td');
    }
    if (!cell) {
      showToast('Click a spreadsheet cell to calculate formula', 'info');
      return;
    }

    const selectedCells = Array.from(table.querySelectorAll('td.excel-cell-selected'));
    let nums = [];
    let targetCell = cell;

    if (selectedCells.length > 1) {
      selectedCells.forEach(c => {
        const val = parseFloat(c.textContent.replace(/[^0-9.-]/g, ''));
        if (!isNaN(val)) nums.push(val);
      });
      const lastSelected = selectedCells[selectedCells.length - 1];
      // Problem 1.7: Place formula answer in front/next cell instead of below cell!
      if (lastSelected.nextElementSibling && lastSelected.nextElementSibling.tagName === 'TD') {
        targetCell = lastSelected.nextElementSibling;
      } else {
        targetCell = lastSelected;
      }
    } else {
      if (cell.nextElementSibling && cell.nextElementSibling.tagName === 'TD') {
        targetCell = cell.nextElementSibling;
      }
      const curRowIdx = cell.closest('tr')?.rowIndex || 0;
      const colIdx = cell.cellIndex;
      const rows = Array.from(table.rows);
      for (let r = 1; r < curRowIdx; r++) {
        const c = rows[r]?.cells[colIdx];
        if (c && c !== cell) {
          const val = parseFloat(c.textContent.replace(/[^0-9.-]/g, ''));
          if (!isNaN(val)) nums.push(val);
        }
      }
      if (nums.length === 0) {
        const tr = cell.closest('tr');
        if (tr) {
          for (let c = 1; c < colIdx; c++) {
            const cellLeft = tr.cells[c];
            if (cellLeft && cellLeft !== cell) {
              const val = parseFloat(cellLeft.textContent.replace(/[^0-9.-]/g, ''));
              if (!isNaN(val)) nums.push(val);
            }
          }
        }
      }
      if (nums.length === 0) {
        rows.forEach(r => {
          const c = r.cells[colIdx];
          if (c && c !== cell) {
            const val = parseFloat(c.textContent.replace(/[^0-9.-]/g, ''));
            if (!isNaN(val)) nums.push(val);
          }
        });
      }
    }

    let result = 0;
    if (nums.length === 0) {
      targetCell.textContent = `=${funcName}()`;
      window._activeExcelCell = targetCell;
      const fi = $('#excelFormulaInput');
      if (fi) fi.value = targetCell.textContent;
      window.DocFlow.Editor?.notifyChange();
      restoreCellFocus(targetCell);
      showToast(`Inserted =${funcName}() formula into cell`, 'info');
      return;
    }

    if (funcName === 'SUM') result = nums.reduce((a, b) => a + b, 0);
    else if (funcName === 'AVERAGE') result = Number((nums.reduce((a, b) => a + b, 0) / nums.length).toFixed(2));
    else if (funcName === 'COUNT') result = nums.length;
    else if (funcName === 'MAX') result = Math.max(...nums);
    else if (funcName === 'MIN') result = Math.min(...nums);
    else if (funcName === 'MEDIAN') {
      const sorted = [...nums].sort((a, b) => a - b);
      const mid = Math.floor(sorted.length / 2);
      result = sorted.length % 2 !== 0 ? sorted[mid] : Number(((sorted[mid - 1] + sorted[mid]) / 2).toFixed(2));
    } else if (funcName === 'PRODUCT') {
      result = nums.reduce((a, b) => a * b, 1);
    } else if (funcName === 'COUNTA') {
      result = nums.length;
    } else if (funcName === 'STDEV') {
      const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
      const variance = nums.reduce((a, b) => a + Math.pow(b - mean, 2), 0) / (nums.length > 1 ? nums.length - 1 : 1);
      result = Number(Math.sqrt(variance).toFixed(2));
    } else if (funcName === 'ROUND') {
      result = Math.round(nums[nums.length - 1] || nums[0] || 0);
    } else if (funcName === 'CONCAT') {
      const texts = selectedCells.length > 0 ? selectedCells.map(c => c.textContent.trim()) : [cell.textContent.trim()];
      result = texts.join(' ');
    } else if (funcName === 'UPPER') {
      result = (cell.textContent || '').toUpperCase();
    } else if (funcName === 'LOWER') {
      result = (cell.textContent || '').toLowerCase();
    } else if (funcName === 'IF') {
      const val = nums[0] || parseFloat(cell.textContent) || 0;
      result = val > 0 ? 'TRUE' : 'FALSE';
    } else if (funcName === 'NOW') {
      result = new Date().toLocaleDateString() + ' ' + new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    } else if (funcName === 'ABS') {
      result = Math.abs(nums[0] || parseFloat(cell.textContent) || 0);
    } else if (funcName === 'SQRT') {
      const v = Math.max(0, nums[0] || parseFloat(cell.textContent) || 0);
      result = Number(Math.sqrt(v).toFixed(2));
    } else if (funcName === 'POWER') {
      const base = nums[0] || parseFloat(cell.textContent) || 1;
      const exp = nums[1] || 2;
      result = Math.pow(base, exp);
    } else if (funcName === 'MOD') {
      const a = nums[0] || parseFloat(cell.textContent) || 0;
      const b = nums[1] || 1;
      result = a % b;
    } else if (funcName === 'INT') {
      result = Math.floor(nums[0] || parseFloat(cell.textContent) || 0);
    } else if (funcName === 'COUNTIF') {
      result = nums.filter(n => n > 0).length;
    } else if (funcName === 'SUMIF') {
      result = nums.filter(n => n > 0).reduce((a, b) => a + b, 0);
    } else if (funcName === 'LEN') {
      result = (cell.textContent || '').trim().length;
    } else if (funcName === 'TRIM') {
      result = (cell.textContent || '').trim().replace(/\s+/g, ' ');
    } else if (funcName === 'LEFT') {
      result = (cell.textContent || '').trim().slice(0, 3);
    } else if (funcName === 'RIGHT') {
      result = (cell.textContent || '').trim().slice(-3);
    } else if (funcName === 'AND') {
      result = nums.length > 0 && nums.every(n => n > 0) ? 'TRUE' : 'FALSE';
    } else if (funcName === 'OR') {
      result = nums.some(n => n > 0) ? 'TRUE' : 'FALSE';
    } else if (funcName === 'NOT') {
      const v = nums[0] || parseFloat(cell.textContent) || 0;
      result = v > 0 ? 'FALSE' : 'TRUE';
    } else if (funcName === 'TODAY') {
      result = new Date().toISOString().slice(0, 10);
    } else if (funcName === 'YEAR') {
      result = new Date().getFullYear();
    } else if (funcName === 'MONTH') {
      result = new Date().getMonth() + 1;
    } else if (funcName === 'DAY') {
      result = new Date().getDate();
    } else if (funcName === 'CEILING') {
      result = Math.ceil(nums[0] || parseFloat(cell.textContent) || 0);
    } else if (funcName === 'FLOOR') {
      result = Math.floor(nums[0] || parseFloat(cell.textContent) || 0);
    } else if (funcName === 'LOG') {
      const v = Math.max(0.0001, nums[0] || parseFloat(cell.textContent) || 1);
      result = Number(Math.log10(v).toFixed(4));
    } else if (funcName === 'LN') {
      const v = Math.max(0.0001, nums[0] || parseFloat(cell.textContent) || 1);
      result = Number(Math.log(v).toFixed(4));
    } else if (funcName === 'EXP') {
      result = Number(Math.exp(nums[0] || parseFloat(cell.textContent) || 0).toFixed(4));
    } else if (funcName === 'SIGN') {
      result = Math.sign(nums[0] || parseFloat(cell.textContent) || 0);
    } else if (funcName === 'QUOTIENT') {
      const a = nums[0] || parseFloat(cell.textContent) || 0;
      const b = nums[1] || 1;
      result = Math.floor(a / (b || 1));
    } else if (funcName === 'RAND') {
      result = Number(Math.random().toFixed(4));
    } else if (funcName === 'RANDBETWEEN') {
      const min = Math.min(nums[0] || 1, nums[1] || 100);
      const max = Math.max(nums[0] || 1, nums[1] || 100);
      result = Math.floor(Math.random() * (max - min + 1)) + min;
    } else if (funcName === 'AVERAGEA') {
      result = nums.length ? Number((nums.reduce((a, b) => a + b, 0) / nums.length).toFixed(2)) : 0;
    } else if (funcName === 'COUNTBLANK') {
      result = table ? Array.from(table.querySelectorAll('td')).filter(c => !c.textContent.trim()).length : 0;
    } else if (funcName === 'VAR') {
      const mean = nums.reduce((a, b) => a + b, 0) / (nums.length || 1);
      result = Number((nums.reduce((a, b) => a + Math.pow(b - mean, 2), 0) / (nums.length > 1 ? nums.length - 1 : 1)).toFixed(2));
    } else if (funcName === 'MODE') {
      const freq = {};
      nums.forEach(n => freq[n] = (freq[n] || 0) + 1);
      let maxCount = 0;
      let modeVal = nums[0] || 0;
      for (const [k, v] of Object.entries(freq)) {
        if (v > maxCount) { maxCount = v; modeVal = Number(k); }
      }
      result = modeVal;
    } else if (funcName === 'PROPER') {
      const txt = (cell.textContent || '').trim().toLowerCase();
      result = txt.replace(/\b\w/g, c => c.toUpperCase());
    } else if (funcName === 'REPT') {
      const txt = (cell.textContent || '★').trim();
      result = txt.repeat(Math.min(10, Math.max(1, nums[0] || 3)));
    } else if (funcName === 'SUBSTITUTE') {
      result = (cell.textContent || '').trim().replace(/,/g, ';');
    } else if (funcName === 'ISNUMBER') {
      const txt = cell.textContent.trim();
      result = (!isNaN(parseFloat(txt)) && isFinite(txt)) ? 'TRUE' : 'FALSE';
    } else if (funcName === 'ISTEXT') {
      const txt = cell.textContent.trim();
      result = (isNaN(parseFloat(txt)) && txt.length > 0) ? 'TRUE' : 'FALSE';
    } else if (funcName === 'ISBLANK') {
      result = cell.textContent.trim() === '' ? 'TRUE' : 'FALSE';
    } else if (funcName === 'WEEKDAY') {
      result = new Date().getDay() + 1;
    } else if (funcName === 'HOUR') {
      result = new Date().getHours();
    } else if (funcName === 'MINUTE') {
      result = new Date().getMinutes();
    } else if (funcName === 'SECOND') {
      result = new Date().getSeconds();
    } else if (funcName === 'DATE') {
      const now = new Date();
      result = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
    } else if (funcName === 'FACT') {
      const n = Math.min(20, Math.max(0, Math.floor(nums[0] || parseFloat(cell.textContent) || 0)));
      let f = 1;
      for (let i = 2; i <= n; i++) f *= i;
      result = f;
    } else if (funcName === 'GCD') {
      const gcdTwo = (x, y) => (!y ? x : gcdTwo(y, x % y));
      const intNums = (nums.length ? nums : [parseFloat(cell.textContent) || 1]).map(n => Math.abs(Math.round(n)));
      result = intNums.reduce((acc, val) => gcdTwo(acc, val), intNums[0] || 1);
    } else if (funcName === 'LCM') {
      const gcdTwo = (x, y) => (!y ? x : gcdTwo(y, x % y));
      const lcmTwo = (x, y) => (x * y === 0 ? 0 : Math.abs(x * y) / gcdTwo(x, y));
      const intNums = (nums.length ? nums : [parseFloat(cell.textContent) || 1]).map(n => Math.abs(Math.round(n)));
      result = intNums.reduce((acc, val) => lcmTwo(acc, val), intNums[0] || 1);
    } else if (funcName === 'TRUNC') {
      result = Math.trunc(nums[0] || parseFloat(cell.textContent) || 0);
    } else if (funcName === 'PI') {
      result = Number(Math.PI.toFixed(5));
    } else if (funcName === 'LARGE') {
      const sorted = [...nums].sort((a, b) => b - a);
      result = sorted.length > 1 ? sorted[1] : (sorted[0] || 0);
    } else if (funcName === 'SMALL') {
      const sorted = [...nums].sort((a, b) => a - b);
      result = sorted.length > 1 ? sorted[1] : (sorted[0] || 0);
    } else if (funcName === 'RANK') {
      const sorted = [...nums].sort((a, b) => b - a);
      const val = parseFloat(cell.textContent) || nums[0] || 0;
      const rIdx = sorted.indexOf(val);
      result = rIdx !== -1 ? rIdx + 1 : 1;
    } else if (funcName === 'CLEAN') {
      result = (cell.textContent || '').replace(/[\x00-\x1F\x7F-\x9F]/g, '').trim();
    } else if (funcName === 'EXACT') {
      if (selectedCells.length >= 2) {
        result = selectedCells[0].textContent.trim() === selectedCells[1].textContent.trim() ? 'TRUE' : 'FALSE';
      } else {
        result = cell.textContent.trim().length > 0 ? 'TRUE' : 'FALSE';
      }
    } else if (funcName === 'REPLACE') {
      const str = cell.textContent || '';
      result = str.replace(/[0-9]/g, '*');
    } else if (funcName === 'T') {
      const txt = (cell.textContent || '').trim();
      result = isNaN(parseFloat(txt)) ? txt : '';
    } else if (funcName === 'XOR') {
      result = (nums.filter(n => n > 0).length % 2 === 1) ? 'TRUE' : 'FALSE';
    } else if (funcName === 'IFERROR') {
      const txt = (cell.textContent || '').trim();
      result = (/error|#value|#div|nan|undefined/i.test(txt)) ? '0' : (txt || '0');
    } else if (funcName === 'DAYS') {
      result = 30;
      if (selectedCells.length >= 2) {
        const d1 = new Date(selectedCells[0].textContent.trim());
        const d2 = new Date(selectedCells[1].textContent.trim());
        if (!isNaN(d1) && !isNaN(d2)) {
          result = Math.round(Math.abs(d2 - d1) / (1000 * 60 * 60 * 24));
        }
      }
    } else if (funcName === 'YEARFRAC') {
      result = 0.25;
      if (selectedCells.length >= 2) {
        const d1 = new Date(selectedCells[0].textContent.trim());
        const d2 = new Date(selectedCells[1].textContent.trim());
        if (!isNaN(d1) && !isNaN(d2)) {
          result = Number((Math.abs(d2 - d1) / (1000 * 60 * 60 * 24 * 365.25)).toFixed(3));
        }
      }
    }

    window.DocFlow.Editor?.saveSnapshot?.();
    targetCell.textContent = String(result);
    targetCell.style.fontWeight = 'bold';
    window._activeExcelCell = targetCell;
    const fi = $('#excelFormulaInput');
    if (fi) fi.value = String(result);
    const cb = document.querySelector('.excel-coord-box');
    if (cb && targetCell.dataset.coord) cb.value = targetCell.dataset.coord;
    window.DocFlow.Editor?.notifyChange();
    showToast(`Formula ${funcName} calculated: ${result}`, 'success');
    restoreCellFocus(targetCell);
  }

  // Issue 1: Position Excel chart 5 cells after the last data cell without changing cell numbers
  function updateExcelChartPositions(excelContainer) {
    if (!excelContainer) excelContainer = document.querySelector('.excel-spreadsheet-container');
    if (!excelContainer) return;

    const viewport = excelContainer.querySelector('.excel-sheet-viewport');
    const table = excelContainer.querySelector('.excel-grid-table');
    const chartArea = viewport?.querySelector('.excel-chart-dock-area');
    if (!viewport || !table || !chartArea) return;

    const charts = chartArea.querySelectorAll('.doc-chart-container');
    if (!charts.length) {
      chartArea.style.display = 'none';
      return;
    }
    chartArea.style.display = 'flex';

    // 1. Find last cell containing data in the table
    let maxDataRowIndex = 0;
    const trs = Array.from(table.querySelectorAll('tbody tr'));
    trs.forEach((tr, idx) => {
      const rowNum = idx + 1;
      const hasData = Array.from(tr.querySelectorAll('td')).some(td => {
        return (td.textContent || '').trim().length > 0 ||
          td.dataset.customFill === 'true' ||
          (td.style.backgroundColor && td.style.backgroundColor !== 'transparent') ||
          td.querySelector('img, svg, canvas, .excel-text-highlight');
      });
      if (hasData) {
        maxDataRowIndex = Math.max(maxDataRowIndex, rowNum);
      }
    });

    if (maxDataRowIndex === 0) maxDataRowIndex = 1;

    // Target row: 5 cells after the last cell containing data
    const targetRowIndex = maxDataRowIndex + 5;

    // Ensure rows exist in tbody up to targetRowIndex + 15 without altering existing coordinates
    const tbody = table.querySelector('tbody') || table;
    const thead = table.querySelector('thead tr');
    const totalCols = thead ? thead.querySelectorAll('.excel-col-hdr').length : 10;
    const getLetter = window.DocFlow.FileIO?.getExcelColLetter || (i => {
      let letter = '';
      let temp = i;
      while (temp >= 0) {
        letter = String.fromCharCode((temp % 26) + 65) + letter;
        temp = Math.floor(temp / 26) - 1;
      }
      return letter;
    });

    let currentRows = tbody.querySelectorAll('tr').length;
    const neededRows = Math.max(targetRowIndex + 15, currentRows);
    if (neededRows > currentRows) {
      for (let r = currentRows + 1; r <= neededRows; r++) {
        const tr = document.createElement('tr');
        const rowHdr = document.createElement('th');
        rowHdr.className = 'excel-row-hdr';
        rowHdr.contentEditable = 'false';
        rowHdr.textContent = r;
        tr.appendChild(rowHdr);
        for (let c = 0; c < totalCols; c++) {
          const td = document.createElement('td');
          td.contentEditable = 'true';
          td.dataset.coord = `${getLetter(c)}${r}`;
          tr.appendChild(td);
        }
        tbody.appendChild(tr);
      }
      setupExcelInteractions();
    }

    const allRows = tbody.querySelectorAll('tr');
    const targetTr = allRows[targetRowIndex - 1] || allRows[allRows.length - 1];
    if (targetTr) {
      const firstTd = targetTr.querySelector('td');
      const leftOffset = firstTd ? firstTd.offsetLeft : 54;
      chartArea.style.top = (targetTr.offsetTop || 0) + 'px';
      chartArea.style.left = leftOffset + 'px';
    }
  }

  // Visual Chart Generator (Issue 5: 9 Chart Types with Corner Resize & Drag)
  function insertChartIntoDocument() {
    if (window.DocFlow.currentMode !== 'edit') {
      showToast('Open a document in edit mode first', 'info');
      return;
    }
    window.DocFlow.Editor?.saveSnapshot?.();
    const chartType = $('#chartTypeSelect')?.value || 'column';
    const chartTitle = $('#chartTitleInput')?.value.trim() || 'Data Chart';
    const valInput = $('#chartValuesInput')?.value.trim() || '45, 82, 63, 95';
    const values = valInput.split(',').map(v => parseFloat(v.trim()) || 0);
    const labels = ['Q1', 'Q2', 'Q3', 'Q4', 'Q5', 'Q6', 'Q7', 'Q8'].slice(0, values.length);
    const maxVal = Math.max(...values, 10);
    const colors = ['#0284c7', '#16a34a', '#ea580c', '#8b5cf6', '#eab308', '#ec4899', '#06b6d4'];

    const w = 520;
    const h = 280;
    let svgContent = '';

    if (chartType === 'column') {
      const padLeft = 45, padBottom = 35, padTop = 30, padRight = 20;
      const plotW = w - padLeft - padRight;
      const plotH = h - padTop - padBottom;
      const barWidth = Math.min(50, Math.floor((plotW / values.length) * 0.65));
      const colStep = plotW / values.length;

      svgContent += `<line x1="${padLeft}" y1="${h - padBottom}" x2="${w - padRight}" y2="${h - padBottom}" stroke="var(--border, #cbd5e1)" stroke-width="1.5" />`;
      svgContent += `<line x1="${padLeft}" y1="${padTop}" x2="${padLeft}" y2="${h - padBottom}" stroke="var(--border, #cbd5e1)" stroke-width="1.5" />`;

      values.forEach((val, idx) => {
        const barH = Math.round((val / maxVal) * (plotH - 20));
        const barX = Math.round(padLeft + idx * colStep + (colStep - barWidth) / 2);
        const barY = h - padBottom - barH;
        const color = colors[idx % colors.length];

        svgContent += `<rect x="${barX}" y="${barY}" width="${barWidth}" height="${barH}" rx="3" fill="${color}" />`;
        svgContent += `<text x="${barX + barWidth / 2}" y="${barY - 6}" font-size="11" font-weight="600" text-anchor="middle" fill="var(--text-primary, #334155)">${val}</text>`;
        svgContent += `<text x="${barX + barWidth / 2}" y="${h - padBottom + 16}" font-size="11" text-anchor="middle" fill="var(--text-muted, #64748b)">${labels[idx] || `Item ${idx + 1}`}</text>`;
      });
    } else if (chartType === 'bar') {
      const padLeft = 60, padBottom = 25, padTop = 30, padRight = 45;
      const plotW = w - padLeft - padRight;
      const plotH = h - padTop - padBottom;
      const barHeight = Math.min(30, Math.floor((plotH / values.length) * 0.65));
      const rowStep = plotH / values.length;

      svgContent += `<line x1="${padLeft}" y1="${h - padBottom}" x2="${padLeft}" y2="${padTop}" stroke="var(--border, #cbd5e1)" stroke-width="1.5" />`;

      values.forEach((val, idx) => {
        const barW = Math.round((val / maxVal) * plotW);
        const barY = Math.round(padTop + idx * rowStep + (rowStep - barHeight) / 2);
        const color = colors[idx % colors.length];

        svgContent += `<rect x="${padLeft}" y="${barY}" width="${barW}" height="${barHeight}" rx="3" fill="${color}" />`;
        svgContent += `<text x="${padLeft - 8}" y="${barY + barHeight / 2 + 4}" font-size="11" text-anchor="end" fill="var(--text-muted, #64748b)">${labels[idx] || `Item ${idx + 1}`}</text>`;
        svgContent += `<text x="${padLeft + barW + 8}" y="${barY + barHeight / 2 + 4}" font-size="11" font-weight="600" fill="var(--text-primary, #334155)">${val}</text>`;
      });
    } else if (chartType === 'line') {
      const padLeft = 45, padBottom = 35, padTop = 30, padRight = 20;
      const plotW = w - padLeft - padRight;
      const plotH = h - padTop - padBottom;
      const step = plotW / (values.length - 1 || 1);

      svgContent += `<line x1="${padLeft}" y1="${h - padBottom}" x2="${w - padRight}" y2="${h - padBottom}" stroke="var(--border, #cbd5e1)" stroke-width="1.5" />`;
      svgContent += `<line x1="${padLeft}" y1="${padTop}" x2="${padLeft}" y2="${h - padBottom}" stroke="var(--border, #cbd5e1)" stroke-width="1.5" />`;

      let points = [];
      values.forEach((val, idx) => {
        const px = Math.round(padLeft + idx * step);
        const py = Math.round(h - padBottom - (val / maxVal) * (plotH - 20));
        points.push(`${px},${py}`);
        svgContent += `<circle cx="${px}" cy="${py}" r="5" fill="#0284c7" stroke="#ffffff" stroke-width="2" />`;
        svgContent += `<text x="${px}" y="${py - 8}" font-size="11" font-weight="600" text-anchor="middle" fill="var(--text-primary, #334155)">${val}</text>`;
        svgContent += `<text x="${px}" y="${h - padBottom + 16}" font-size="11" text-anchor="middle" fill="var(--text-muted, #64748b)">${labels[idx] || `P${idx + 1}`}</text>`;
      });
      svgContent = `<polyline points="${points.join(' ')}" fill="none" stroke="#0284c7" stroke-width="3" />` + svgContent;
    } else if (chartType === 'doughnut') {
      const cx = w / 2 - 40, cy = h / 2 + 8, r = 85, rInner = 52;
      const total = values.reduce((a, b) => a + b, 0) || 1;
      let startAngle = 0;

      values.forEach((val, idx) => {
        const sliceAngle = (val / total) * 2 * Math.PI;
        const endAngle = startAngle + sliceAngle;
        const x1 = cx + r * Math.cos(startAngle);
        const y1 = cy + r * Math.sin(startAngle);
        const x2 = cx + r * Math.cos(endAngle);
        const y2 = cy + r * Math.sin(endAngle);
        const x3 = cx + rInner * Math.cos(endAngle);
        const y3 = cy + rInner * Math.sin(endAngle);
        const x4 = cx + rInner * Math.cos(startAngle);
        const y4 = cy + rInner * Math.sin(startAngle);
        const largeArc = sliceAngle > Math.PI ? 1 : 0;
        const color = colors[idx % colors.length];

        const pathData = `M ${x1} ${y1} A ${r} ${r} 0 ${largeArc} 1 ${x2} ${y2} L ${x3} ${y3} A ${rInner} ${rInner} 0 ${largeArc} 0 ${x4} ${y4} Z`;
        svgContent += `<path d="${pathData}" fill="${color}" stroke="var(--bg-secondary, #ffffff)" stroke-width="1.5" />`;

        const legY = 32 + idx * 24;
        const pct = Math.round((val / total) * 100);
        svgContent += `<rect x="${w - 110}" y="${legY}" width="12" height="12" rx="2" fill="${color}" />`;
        svgContent += `<text x="${w - 92}" y="${legY + 10}" font-size="11" fill="var(--text-primary, #334155)">${labels[idx] || `Item ${idx + 1}`} (${pct}%)</text>`;

        startAngle = endAngle;
      });

      svgContent += `<text x="${cx}" y="${cy - 4}" font-size="11" font-weight="700" text-anchor="middle" fill="var(--text-muted, #64748b)">TOTAL</text>`;
      svgContent += `<text x="${cx}" y="${cy + 16}" font-size="16" font-weight="800" text-anchor="middle" fill="var(--text-primary, #0f172a)">${total}</text>`;
    } else if (chartType === 'area') {
      const padLeft = 45, padBottom = 35, padTop = 30, padRight = 20;
      const plotW = w - padLeft - padRight;
      const plotH = h - padTop - padBottom;
      const step = plotW / (values.length - 1 || 1);
      const gradId = 'areaGrad_' + Math.floor(Math.random() * 100000);

      svgContent += `<defs>
        <linearGradient id="${gradId}" x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stop-color="#0284c7" stop-opacity="0.45" />
          <stop offset="100%" stop-color="#0284c7" stop-opacity="0.05" />
        </linearGradient>
      </defs>`;
      svgContent += `<line x1="${padLeft}" y1="${h - padBottom}" x2="${w - padRight}" y2="${h - padBottom}" stroke="var(--border, #cbd5e1)" stroke-width="1.5" />`;
      svgContent += `<line x1="${padLeft}" y1="${padTop}" x2="${padLeft}" y2="${h - padBottom}" stroke="var(--border, #cbd5e1)" stroke-width="1.5" />`;

      let points = [];
      let areaPoints = [`${padLeft},${h - padBottom}`];
      values.forEach((val, idx) => {
        const px = Math.round(padLeft + idx * step);
        const py = Math.round(h - padBottom - (val / maxVal) * (plotH - 20));
        points.push(`${px},${py}`);
        areaPoints.push(`${px},${py}`);
      });
      areaPoints.push(`${padLeft + (values.length - 1) * step},${h - padBottom}`);

      svgContent += `<polygon points="${areaPoints.join(' ')}" fill="url(#${gradId})" />`;
      svgContent += `<polyline points="${points.join(' ')}" fill="none" stroke="#0284c7" stroke-width="3" />`;

      values.forEach((val, idx) => {
        const px = Math.round(padLeft + idx * step);
        const py = Math.round(h - padBottom - (val / maxVal) * (plotH - 20));
        svgContent += `<circle cx="${px}" cy="${py}" r="5" fill="#0284c7" stroke="#ffffff" stroke-width="2" />`;
        svgContent += `<text x="${px}" y="${py - 8}" font-size="11" font-weight="600" text-anchor="middle" fill="var(--text-primary, #334155)">${val}</text>`;
        svgContent += `<text x="${px}" y="${h - padBottom + 16}" font-size="11" text-anchor="middle" fill="var(--text-muted, #64748b)">${labels[idx] || `P${idx + 1}`}</text>`;
      });
    } else if (chartType === 'radar') {
      const cx = w / 2 - 40, cy = h / 2 + 8, r = 85;
      const count = values.length || 4;

      [0.33, 0.66, 1.0].forEach(factor => {
        let gridPts = [];
        for (let i = 0; i < count; i++) {
          const angle = (i * 2 * Math.PI / count) - (Math.PI / 2);
          gridPts.push(`${cx + r * factor * Math.cos(angle)},${cy + r * factor * Math.sin(angle)}`);
        }
        svgContent += `<polygon points="${gridPts.join(' ')}" fill="none" stroke="var(--border, #cbd5e1)" stroke-width="1" stroke-dasharray="2 2" />`;
      });

      let dataPts = [];
      for (let i = 0; i < count; i++) {
        const angle = (i * 2 * Math.PI / count) - (Math.PI / 2);
        const sx = cx + r * Math.cos(angle);
        const sy = cy + r * Math.sin(angle);
        svgContent += `<line x1="${cx}" y1="${cy}" x2="${sx}" y2="${sy}" stroke="var(--border, #cbd5e1)" stroke-width="1" />`;

        const lx = cx + (r + 16) * Math.cos(angle);
        const ly = cy + (r + 16) * Math.sin(angle) + 4;
        svgContent += `<text x="${lx}" y="${ly}" font-size="10" font-weight="600" text-anchor="middle" fill="var(--text-muted, #64748b)">${labels[i] || `A${i + 1}`}</text>`;

        const val = values[i] || 0;
        const dist = (val / maxVal) * r;
        const dx = cx + dist * Math.cos(angle);
        const dy = cy + dist * Math.sin(angle);
        dataPts.push(`${dx},${dy}`);
      }

      svgContent += `<polygon points="${dataPts.join(' ')}" fill="rgba(139, 92, 246, 0.35)" stroke="#8b5cf6" stroke-width="2.5" />`;
      dataPts.forEach((pt) => {
        const [px, py] = pt.split(',');
        svgContent += `<circle cx="${px}" cy="${py}" r="4" fill="#8b5cf6" stroke="#ffffff" stroke-width="1.5" />`;
      });
    } else if (chartType === 'scatter') {
      const padLeft = 45, padBottom = 35, padTop = 30, padRight = 20;
      const plotW = w - padLeft - padRight;
      const plotH = h - padTop - padBottom;

      svgContent += `<line x1="${padLeft}" y1="${h - padBottom}" x2="${w - padRight}" y2="${h - padBottom}" stroke="var(--border, #cbd5e1)" stroke-width="1.5" />`;
      svgContent += `<line x1="${padLeft}" y1="${padTop}" x2="${padLeft}" y2="${h - padBottom}" stroke="var(--border, #cbd5e1)" stroke-width="1.5" />`;

      for (let g = 1; g <= 3; g++) {
        const gy = Math.round(h - padBottom - (g / 4) * plotH);
        svgContent += `<line x1="${padLeft}" y1="${gy}" x2="${w - padRight}" y2="${gy}" stroke="var(--border, #cbd5e1)" stroke-width="1" stroke-dasharray="3 3" opacity="0.6" />`;
      }

      const step = plotW / (values.length - 1 || 1);
      values.forEach((val, idx) => {
        const px = Math.round(padLeft + idx * step);
        const py = Math.round(h - padBottom - (val / maxVal) * (plotH - 20));

        svgContent += `<circle cx="${px}" cy="${py}" r="8" fill="rgba(234, 88, 12, 0.2)" />`;
        svgContent += `<circle cx="${px}" cy="${py}" r="5" fill="#ea580c" stroke="#ffffff" stroke-width="2" />`;
        svgContent += `<text x="${px}" y="${py - 10}" font-size="11" font-weight="600" text-anchor="middle" fill="var(--text-primary, #334155)">${val}</text>`;
        svgContent += `<text x="${px}" y="${h - padBottom + 16}" font-size="11" text-anchor="middle" fill="var(--text-muted, #64748b)">${labels[idx] || `P${idx + 1}`}</text>`;
      });
    } else if (chartType === 'stacked') {
      const padLeft = 45, padBottom = 35, padTop = 30, padRight = 20;
      const plotW = w - padLeft - padRight;
      const plotH = h - padTop - padBottom;
      const barWidth = Math.min(48, Math.floor((plotW / values.length) * 0.65));
      const colStep = plotW / values.length;

      svgContent += `<line x1="${padLeft}" y1="${h - padBottom}" x2="${w - padRight}" y2="${h - padBottom}" stroke="var(--border, #cbd5e1)" stroke-width="1.5" />`;
      svgContent += `<line x1="${padLeft}" y1="${padTop}" x2="${padLeft}" y2="${h - padBottom}" stroke="var(--border, #cbd5e1)" stroke-width="1.5" />`;

      values.forEach((val, idx) => {
        const totalBarH = Math.round((val / maxVal) * (plotH - 20));
        const seg1H = Math.round(totalBarH * 0.6);
        const seg2H = totalBarH - seg1H;
        const barX = Math.round(padLeft + idx * colStep + (colStep - barWidth) / 2);
        const seg1Y = h - padBottom - seg1H;
        const seg2Y = seg1Y - seg2H;

        svgContent += `<rect x="${barX}" y="${seg1Y}" width="${barWidth}" height="${seg1H}" fill="#0284c7" />`;
        svgContent += `<rect x="${barX}" y="${seg2Y}" width="${barWidth}" height="${seg2H}" rx="3" fill="#10b981" />`;

        svgContent += `<text x="${barX + barWidth / 2}" y="${seg2Y - 6}" font-size="11" font-weight="700" text-anchor="middle" fill="var(--text-primary, #334155)">${val}</text>`;
        svgContent += `<text x="${barX + barWidth / 2}" y="${h - padBottom + 16}" font-size="11" text-anchor="middle" fill="var(--text-muted, #64748b)">${labels[idx] || `Item ${idx + 1}`}</text>`;
      });

      svgContent += `<rect x="${w - 140}" y="${padTop}" width="10" height="10" fill="#0284c7" />`;
      svgContent += `<text x="${w - 124}" y="${padTop + 9}" font-size="10" fill="var(--text-primary, #334155)">Series A (60%)</text>`;
      svgContent += `<rect x="${w - 140}" y="${padTop + 16}" width="10" height="10" fill="#10b981" />`;
      svgContent += `<text x="${w - 124}" y="${padTop + 25}" font-size="10" fill="var(--text-primary, #334155)">Series B (40%)</text>`;
    } else {
      const cx = w / 2 - 40, cy = h / 2 + 8, r = 85;
      const total = values.reduce((a, b) => a + b, 0) || 1;
      let startAngle = 0;

      values.forEach((val, idx) => {
        const sliceAngle = (val / total) * 2 * Math.PI;
        const endAngle = startAngle + sliceAngle;
        const x1 = cx + r * Math.cos(startAngle);
        const y1 = cy + r * Math.sin(startAngle);
        const x2 = cx + r * Math.cos(endAngle);
        const y2 = cy + r * Math.sin(endAngle);
        const largeArc = sliceAngle > Math.PI ? 1 : 0;
        const color = colors[idx % colors.length];

        const pathData = `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${largeArc} 1 ${x2} ${y2} Z`;
        svgContent += `<path d="${pathData}" fill="${color}" stroke="#ffffff" stroke-width="1.5" />`;

        const legY = 40 + idx * 24;
        const pct = Math.round((val / total) * 100);
        svgContent += `<rect x="${w - 110}" y="${legY}" width="12" height="12" rx="2" fill="${color}" />`;
        svgContent += `<text x="${w - 92}" y="${legY + 10}" font-size="11" fill="var(--text-primary, #334155)">${labels[idx] || `Item ${idx + 1}`} (${pct}%)</text>`;

        startAngle = endAngle;
      });
    }

    const chartHtml = `
      <div class="doc-chart-container" contenteditable="false" data-wrap="inline" style="margin:6px 12px 6px 0;width:${w}px;max-width:100%;display:inline-block;vertical-align:middle;background:var(--bg-secondary);border:1px solid var(--border);border-radius:8px;padding:14px;box-shadow:var(--shadow-sm);cursor:pointer;position:relative;">
        <div class="chart-header-title" style="font-size:14px;font-weight:700;color:var(--text-primary);margin-bottom:8px;text-align:center;">
          <i class="fas fa-chart-column" style="color:#0284c7;margin-right:6px;"></i>${escHtml(chartTitle)}
        </div>
        <svg class="doc-chart-svg" width="100%" height="${h}" viewBox="0 0 ${w} ${h}" style="overflow:visible;display:block;">
          ${svgContent}
        </svg>
      </div>&nbsp;`;

    const excelContainer = document.querySelector('.excel-spreadsheet-container');
    if (excelContainer) {
      let viewport = excelContainer.querySelector('.excel-sheet-viewport');
      if (!viewport) {
        viewport = document.createElement('div');
        viewport.className = 'excel-sheet-viewport';
        const gridTable = excelContainer.querySelector('.excel-grid-table');
        if (gridTable) {
          gridTable.parentNode.insertBefore(viewport, gridTable);
          viewport.appendChild(gridTable);
        } else {
          excelContainer.appendChild(viewport);
        }
      }
      let chartArea = viewport.querySelector('.excel-chart-dock-area');
      if (!chartArea) {
        chartArea = document.createElement('div');
        chartArea.className = 'excel-chart-dock-area';
        viewport.appendChild(chartArea);
      }
      chartArea.insertAdjacentHTML('beforeend', chartHtml);
      updateExcelChartPositions(excelContainer);
      window.DocFlow.Editor?.notifyChange();
      closeModal('#chartModal');
      showToast('Visual Data Chart placed inside spreadsheet 5 cells after data', 'success');
      setTimeout(() => {
        const newlyInserted = chartArea.querySelector('.doc-chart-container:last-child');
        if (newlyInserted) {
          window.DocFlow.ImageManager?.attachShapeListeners(newlyInserted);
          window.DocFlow.ImageManager?.selectImage(newlyInserted);
          newlyInserted.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        }
      }, 50);
      return;
    }

    if (isPptxDocument()) {
      const curSlide = (window.DocFlow?.getCurrentSlideWrapper?.() || document.querySelector('.pptx-slide-wrapper.active-slide') || document.querySelector('.pptx-slide-card'));
      const card = curSlide ? (curSlide.classList.contains('pptx-slide-card') ? curSlide : curSlide.querySelector('.pptx-slide-card')) : null;
      if (card) {
        const temp = document.createElement('div');
        temp.innerHTML = chartHtml;
        const chartEl = temp.querySelector('.doc-chart-container');
        if (chartEl) {
          const maxW = Math.min(w, Math.max(220, Math.round((card.clientWidth || 720) * 0.55)));
          chartEl.style.width = maxW + 'px';
          chartEl.style.margin = '0';
          placePptSlideElement(card, chartEl, { defaultW: maxW, defaultH: 220 });
          window.DocFlow.Editor?.notifyChange();
          closeModal('#chartModal');
          setTimeout(() => {
            window.DocFlow.ImageManager?.attachShapeListeners?.(chartEl);
            window.DocFlow.ImageManager?.selectImage?.(chartEl);
          }, 30);
          showToast('Visual Data Chart inserted into PowerPoint slide', 'success');
          return;
        }
      }
    }

    window.DocFlow.Editor?.insertHtmlAtCursor(chartHtml);
    window.DocFlow.Editor?.notifyChange();
    if (document.body.classList.contains('docx-mode')) window.DocEditor?.repaginate?.();
    closeModal('#chartModal');
    showToast('Visual Data Chart inserted', 'success');

    setTimeout(() => {
      const chartRoot = document.body.classList.contains('docx-mode') ? document.getElementById('workspace') : $('#editor');
      const charts = chartRoot?.querySelectorAll('.doc-chart-container');
      if (charts && charts.length) {
        const newlyInserted = charts[charts.length - 1];
        window.DocFlow.ImageManager?.attachShapeListeners(newlyInserted);
        window.DocFlow.ImageManager?.selectImage(newlyInserted);
      }
    }, 50);
  }

  // Presentation Slide Show Player (Problem 2: Timer, Autoplay & New Transitions)
  let slideShowSlides = [];
  let currentSlideShowIdx = 0;
  let currentPptTransitionDuration = '1.0';
  let currentPptAnimDuration = '1.0';
  let currentPptAutoAdvance = 0;
  let slideShowAutoPlayTimer = null;
  let slideShowControlsTimer = null;

  function hideSlideShowControls() {
    const controls = $('#slideshowControls') || document.querySelector('#slideshowOverlay .slideshow-controls');
    if (controls) controls.classList.add('controls-hidden');
  }

  function showSlideShowControls() {
    const controls = $('#slideshowControls') || document.querySelector('#slideshowOverlay .slideshow-controls');
    if (controls) controls.classList.remove('controls-hidden');
    clearTimeout(slideShowControlsTimer);
    const overlay = $('#slideshowOverlay');
    if (overlay && overlay.classList.contains('show')) {
      slideShowControlsTimer = setTimeout(hideSlideShowControls, 10000);
    }
  }

  function startSlideShow(fromCurrent = false) {
    if (!isPptxDocument()) {
      showToast('Slide Show presentation mode is only available for PowerPoint (.pptx) documents', 'warning');
      return;
    }
    const editor = $('#editor');
    if (!editor) return;

    let wrappers = Array.from(editor.querySelectorAll('.pptx-slide-wrapper'));
    let slideCards = [];
    if (wrappers.length > 0) {
      slideCards = wrappers.map(w => w.querySelector('.pptx-slide-card') || w);
    } else {
      slideCards = Array.from(editor.querySelectorAll('.pptx-slide-card'));
    }
    if (!slideCards.length) {
      showToast('No slides found to present in this presentation', 'info');
      return;
    }

    // Prevent mobile/desktop virtual keyboard from staying open or re-opening during Slide Show
    if (document.activeElement && document.activeElement !== document.body && typeof document.activeElement.blur === 'function') {
      try { document.activeElement.blur(); } catch (_) { }
    }
    try { window.getSelection()?.removeAllRanges(); } catch (_) { }
    editor.inert = true;

    const wasHiddenDeck = Array.from(slideCards).map(c => {
      const wrap = c.closest('.pptx-slide-wrapper');
      return wrap && wrap.style.display === 'none';
    });

    slideShowSlides = slideCards.map((c, sIdx) => {
      const wrap = c.closest('.pptx-slide-wrapper') || c;
      const trans = wrap.getAttribute('data-transition') || c.getAttribute('data-transition') || 'none';
      const bg = c.style.background || c.style.backgroundColor || wrap.style.background || wrap.style.backgroundColor || '';
      const color = c.style.color || wrap.style.color || '';
      const border = c.style.border || '';
      const ratio = wrap.getAttribute('data-slide-ratio') || c.getAttribute('data-slide-ratio') || (document.body.classList.contains('ppt-standard-4-3') ? '4:3' : '16:9');

      let prevWrapDisp = '';
      let prevWrapVis = '';
      let prevWrapPos = '';
      if (wasHiddenDeck[sIdx] && wrap) {
        prevWrapDisp = wrap.style.display;
        prevWrapVis = wrap.style.visibility;
        prevWrapPos = wrap.style.position;
        wrap.style.visibility = 'hidden';
        wrap.style.position = 'absolute';
        wrap.style.display = 'block';
      }
      const csCard = getComputedStyle(c);
      const cardPad = csCard.padding || '28px 36px';
      const fallbackW = ratio === '4:3' ? 720 : 960;
      const naturalW = Math.max(c.offsetWidth || parseFloat(csCard.maxWidth) || fallbackW, 320);
      const naturalH = Math.max(c.scrollHeight || c.offsetHeight || Math.round(naturalW * (ratio === '4:3' ? 3 / 4 : 9 / 16)), 240);
      if (wasHiddenDeck[sIdx] && wrap) {
        wrap.style.display = prevWrapDisp;
        wrap.style.visibility = prevWrapVis;
        wrap.style.position = prevWrapPos;
      }

      const clone = c.cloneNode(true);
      clone.querySelectorAll('.slide-placeholder-text, .slide-quick-action-bar, .slide-speaker-notes').forEach(el => el.remove());
      clone.querySelectorAll('[contenteditable]').forEach(el => el.removeAttribute('contenteditable'));
      clone.querySelectorAll('[tabindex]').forEach(el => el.removeAttribute('tabindex'));
      clone.querySelectorAll('input, textarea, select').forEach(el => {
        el.setAttribute('disabled', 'disabled');
        el.setAttribute('readonly', 'readonly');
        el.setAttribute('tabindex', '-1');
      });
      clone.removeAttribute('contenteditable');

      return {
        html: clone.innerHTML || '<p>Slide content</p>',
        transition: trans,
        bg: bg,
        color: color,
        border: border,
        ratio: ratio,
        padding: cardPad,
        naturalW: naturalW,
        naturalH: naturalH
      };
    });

    // Start presentation on first slide or current slide
    let startIdx = 0;
    if (fromCurrent && typeof currentActiveSlideIndex === 'number' && currentActiveSlideIndex >= 0 && currentActiveSlideIndex < slideShowSlides.length) {
      startIdx = currentActiveSlideIndex;
    }
    currentSlideShowIdx = startIdx;
    const overlay = $('#slideshowOverlay');
    if (!overlay) return;

    overlay.classList.add('show');
    try {
      document.querySelectorAll('#toastContainer .toast:not(.toast-error)').forEach(t => t.remove());
    } catch (_) { }
    try { overlay.focus({ preventScroll: true }); } catch (_) { }
    showSlideShowIndex(startIdx);
    showSlideShowControls();

    window.removeEventListener('resize', fitActiveSlideShowFrame);
    window.addEventListener('resize', fitActiveSlideShowFrame);
    document.removeEventListener('keydown', handleSlideShowKey);
    document.addEventListener('keydown', handleSlideShowKey);
  }

  function fitActiveSlideShowFrame() {
    const overlay = $('#slideshowOverlay');
    const stageBox = $('#slideshowCurrentSlideBody .slideshow-slide-stage-box');
    const frame = $('#slideshowCurrentSlideBody .slideshow-slide-frame');
    if (!overlay || !overlay.classList.contains('show') || !stageBox || !frame) return;

    const frameW = Math.max(frame.offsetWidth || parseFloat(frame.dataset.naturalW) || 960, 320);
    frame.style.transform = 'none';
    const frameH = Math.max(frame.scrollHeight || 0, frame.offsetHeight || 0, parseFloat(frame.dataset.naturalH) || 540, 240);

    const controlsEl = $('#slideshowControls');
    const controlsReserve = controlsEl ? Math.max(76, (controlsEl.offsetHeight || 44) + 36) : 84;
    const availW = Math.max(240, (overlay.clientWidth || window.innerWidth) - 32);
    const availH = Math.max(200, (overlay.clientHeight || window.innerHeight) - controlsReserve - 20);

    const scale = Math.min(2.25, availW / frameW, availH / frameH);
    stageBox.style.width = Math.round(frameW * scale) + 'px';
    stageBox.style.height = Math.round(frameH * scale) + 'px';
    frame.style.transform = `scale(${scale})`;
  }

  function showSlideShowIndex(idx) {
    if (idx < 0) idx = 0;
    if (idx >= slideShowSlides.length) idx = slideShowSlides.length - 1;
    currentSlideShowIdx = idx;

    const body = $('#slideshowCurrentSlideBody');
    const content = $('#slideshowContent');
    const counter = $('#slideshowCounter');
    const slide = slideShowSlides[idx];
    if (!slide) return;

    if (counter) {
      counter.textContent = `${idx + 1} / ${slideShowSlides.length}`;
    }

    if (content) {
      content.scrollTop = 0;
      content.scrollLeft = 0;
      content.style.background = '#09090b';
      content.style.color = '';
      content.style.border = 'none';

      // Reset all transition animation classes cleanly
      content.className = content.className.replace(/\banim-ppt-[\w-]+\b/g, '').trim();
      content.style.animation = 'none';

      // Apply transition & animation duration timers
      content.style.setProperty('--ppt-trans-dur', (currentPptTransitionDuration || '1.0') + 's');
      content.style.setProperty('--ppt-anim-dur', (currentPptAnimDuration || '1.0') + 's');

      // Force reflow
      void content.offsetWidth;
      content.style.animation = '';

      // Apply slide transition animation (fallback to fade so every slide transition animates)
      const transitionToPlay = (slide.transition && slide.transition !== 'none') ? slide.transition : 'fade';
      content.classList.add(`anim-ppt-${transitionToPlay}`);

      // AutoPlay advance timer (Problem 2)
      clearTimeout(slideShowAutoPlayTimer);
      if (currentPptAutoAdvance > 0 && idx < slideShowSlides.length - 1) {
        slideShowAutoPlayTimer = setTimeout(() => {
          showSlideShowIndex(currentSlideShowIdx + 1);
        }, currentPptAutoAdvance * 1000);
      }
    }

    if (body) {
      const stageBox = document.createElement('div');
      stageBox.className = 'slideshow-slide-stage-box';
      const frame = document.createElement('div');
      frame.className = 'slideshow-slide-frame';
      frame.dataset.naturalW = String(slide.naturalW || 960);
      frame.dataset.naturalH = String(slide.naturalH || 540);
      frame.style.width = `${slide.naturalW || 960}px`;
      frame.style.minHeight = `${slide.naturalH || 540}px`;
      frame.style.padding = slide.padding || '28px 36px';
      frame.style.background = slide.bg || '#ffffff';
      frame.style.color = slide.color || '#1e293b';
      if (slide.border) frame.style.border = slide.border;
      frame.innerHTML = slide.html;

      stageBox.appendChild(frame);
      body.innerHTML = '';
      body.appendChild(stageBox);

      fitActiveSlideShowFrame();
      requestAnimationFrame(fitActiveSlideShowFrame);

      // Trigger / play element animations inside the slide
      const animElements = Array.from(frame.querySelectorAll('[data-animation], [class*="anim-"]'));
      if (animElements.length > 0) {
        animElements.forEach((el, elIdx) => {
          let anim = el.getAttribute('data-animation');
          if (!anim) {
            const m = el.className.match(/\banim-([\w-]+)\b/);
            if (m) anim = m[1];
          }
          if (anim && anim !== 'none') {
            el.className = el.className.replace(/\banim-[\w-]+\b/g, '').trim();
            el.style.animation = 'none';
            el.style.animationDelay = `${elIdx * 0.14}s`;
            el.style.setProperty('--ppt-anim-dur', (currentPptAnimDuration || '1.0') + 's');
            void el.offsetWidth; // Force reflow
            el.style.animation = '';
            el.classList.add(`anim-${anim}`);
          }
        });
      } else {
        const slideComponents = Array.from(frame.querySelectorAll('.slide-title-box, .pptx-slide-title, .slide-content-box, .pptx-slide-body, .slide-nested-card, h1, h2, h3, p'));
        slideComponents.forEach((comp, cIdx) => {
          comp.style.animation = 'none';
          void comp.offsetWidth;
          comp.style.animation = `elemFadeIn 0.5s ease-out ${cIdx * 0.1}s forwards`;
        });
      }
    }
  }

  function exitSlideShow() {
    clearTimeout(slideShowAutoPlayTimer);
    clearTimeout(slideShowControlsTimer);
    const controls = $('#slideshowControls') || document.querySelector('#slideshowOverlay .slideshow-controls');
    if (controls) controls.classList.remove('controls-hidden');
    const editor = $('#editor');
    if (editor) editor.inert = false;
    const overlay = $('#slideshowOverlay');
    if (overlay) overlay.classList.remove('show');
    const content = $('#slideshowContent');
    if (content) {
      const allPptAnimClasses = [
        'anim-ppt-fade', 'anim-ppt-slide', 'anim-ppt-push', 'anim-ppt-zoom', 'anim-ppt-flip',
        'anim-ppt-slide-up', 'anim-ppt-bounce', 'anim-ppt-rotate', 'anim-ppt-wipe', 'anim-ppt-blur', 'anim-ppt-cube',
        'anim-ppt-split', 'anim-ppt-flash', 'anim-ppt-shutter', 'anim-ppt-door', 'anim-ppt-fly-in', 'anim-ppt-fall',
        'anim-ppt-curtains', 'anim-ppt-dissolve', 'anim-ppt-origami', 'anim-ppt-vortex', 'anim-ppt-switch', 'anim-ppt-ripple'
      ];
      allPptAnimClasses.forEach(cls => content.classList.remove(cls));
      content.style.background = '';
      content.style.color = '';
      content.style.border = '';
    }
    window.removeEventListener('resize', fitActiveSlideShowFrame);
    document.removeEventListener('keydown', handleSlideShowKey);
    showToast('Exited presentation slide show', 'info');
  }

  function handleSlideShowKey(e) {
    const overlay = $('#slideshowOverlay');
    if (!overlay || !overlay.classList.contains('show')) return;

    if (e.key === 'ArrowRight' || e.key === ' ' || e.key === 'PageDown') {
      e.preventDefault();
      showSlideShowIndex(currentSlideShowIdx + 1);
      showSlideShowControls();
    } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
      e.preventDefault();
      showSlideShowIndex(currentSlideShowIdx - 1);
      showSlideShowControls();
    } else if (e.key === 'Escape') {
      e.preventDefault();
      exitSlideShow();
    }
  }

  // Layout Tools (Issue 5: Page Orientation, Page Borders, Print Area)
  function togglePageOrientation() {
    if (document.body.classList.contains('docx-mode') && window.DocEditor?.config && window.DocEditor?.setPaperSize) {
      const cfg = window.DocEditor.config;
      const w = cfg.pageH;
      const h = cfg.pageW;
      const isLandscape = w > h;
      window.DocEditor.setPaperSize(w, h, false);
      $('#layoutOrientationBtn')?.classList.toggle('active', isLandscape);
      showToast(isLandscape ? 'Page Orientation: Landscape' : 'Page Orientation: Portrait', 'info');
      return;
    }
    const page = $('.editor-page');
    if (!page) return;
    const isLandscape = page.classList.toggle('landscape-page');
    $('#layoutOrientationBtn')?.classList.toggle('active', isLandscape);
    showToast(isLandscape ? 'Page Orientation: Landscape (11" × 8.5")' : 'Page Orientation: Portrait (8.5" × 11")', 'info');
  }

  function togglePageBorders() {
    const wp = $('#wordpageApp');
    if (document.body.classList.contains('docx-mode') && wp) {
      const hasBorders = wp.classList.toggle('page-borders-mode');
      $('#layoutPageBordersBtn')?.classList.toggle('active', hasBorders);
      showToast(hasBorders ? 'Page Borders: ON' : 'Page Borders: OFF', 'info');
      return;
    }
    const page = $('.editor-page');
    if (!page) return;
    const hasBorders = page.classList.toggle('page-borders-mode');
    $('#layoutPageBordersBtn')?.classList.toggle('active', hasBorders);
    showToast(hasBorders ? 'Page Borders: ON' : 'Page Borders: OFF', 'info');
  }

  function setPrintArea() {
    const wp = $('#wordpageApp');
    if (document.body.classList.contains('docx-mode') && wp) {
      const isArea = wp.classList.toggle('print-area-active');
      $('#layoutPrintAreaBtn')?.classList.toggle('active', isArea);
      showToast(isArea ? 'Print Area defined for document' : 'Print Area cleared', 'info');
      return;
    }
    const page = $('.editor-page');
    if (!page) return;
    const isArea = page.classList.toggle('print-area-active');
    $('#layoutPrintAreaBtn')?.classList.toggle('active', isArea);
    showToast(isArea ? 'Print Area defined for document' : 'Print Area cleared', 'info');
  }

  // True Excel Capacity & Coordinates Controller (Issues 7, 8, 9)
  function jumpToExcelCoord(container, coordStr) {
    if (!container || !coordStr) return;
    const parsed = window.DocFlow.FileIO?.parseExcelCoord ?
      window.DocFlow.FileIO.parseExcelCoord(coordStr) : null;
    if (!parsed) {
      showToast(`Invalid Excel coordinate: "${coordStr}". Valid range: A1 to XFD1048576`, 'error');
      return;
    }

    const { col, row, colLetter } = parsed;
    const targetCoord = `${colLetter}${row}`;
    const table = container.querySelector('.excel-grid-table');
    if (!table) return;

    let targetCell = table.querySelector(`td[data-coord="${targetCoord}"]`);

    if (!targetCell) {
      const tbody = table.querySelector('tbody');
      const thead = table.querySelector('thead tr');
      const getLetter = window.DocFlow.FileIO?.getExcelColLetter || (i => i === 16383 ? 'XFD' : 'A');

      if (row > 100 || col > 50) {
        let colHdr = table.querySelector(`th.excel-col-hdr[data-col="${col}"]`);
        if (!colHdr) {
          const th = document.createElement('th');
          th.className = 'excel-col-hdr';
          th.dataset.col = col;
          th.contentEditable = 'false';
          th.textContent = colLetter;
          thead.appendChild(th);
        }
        let tr = tbody.querySelector(`tr[data-row="${row}"]`);
        if (!tr) {
          tr = document.createElement('tr');
          tr.dataset.row = row;
          const rowHdr = document.createElement('th');
          rowHdr.className = 'excel-row-hdr';
          rowHdr.contentEditable = 'false';
          rowHdr.textContent = row;
          tr.appendChild(rowHdr);
          tbody.appendChild(tr);
        }
        targetCell = tr.querySelector(`td[data-coord="${targetCoord}"]`);
        if (!targetCell) {
          targetCell = document.createElement('td');
          targetCell.contentEditable = 'true';
          targetCell.dataset.coord = targetCoord;
          tr.appendChild(targetCell);
        }
      } else {
        const currentCols = thead.querySelectorAll('.excel-col-hdr').length;
        for (let c = currentCols; c <= col; c++) {
          const th = document.createElement('th');
          th.className = 'excel-col-hdr';
          th.contentEditable = 'false';
          th.textContent = getLetter(c);
          thead.appendChild(th);
        }
        const currentRows = tbody.querySelectorAll('tr').length;
        for (let r = currentRows + 1; r <= row; r++) {
          const tr = document.createElement('tr');
          const rowHdr = document.createElement('th');
          rowHdr.className = 'excel-row-hdr';
          rowHdr.contentEditable = 'false';
          rowHdr.textContent = r;
          tr.appendChild(rowHdr);
          const totalCols = thead.querySelectorAll('.excel-col-hdr').length;
          for (let c = 0; c < totalCols; c++) {
            const td = document.createElement('td');
            td.contentEditable = 'true';
            td.dataset.coord = `${getLetter(c)}${r}`;
            tr.appendChild(td);
          }
          tbody.appendChild(tr);
        }
        targetCell = table.querySelector(`td[data-coord="${targetCoord}"]`);
      }
    }

    if (targetCell) {
      targetCell.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      targetCell.focus();
      window._activeExcelCell = targetCell;
      const coordBox = container.querySelector('.excel-coord-box');
      const formulaInput = container.querySelector('.excel-formula-input');
      if (coordBox) coordBox.value = targetCoord;
      if (formulaInput) formulaInput.value = targetCell.textContent || '';
      showToast(`Jumped to cell ${targetCoord}`, 'info');
    }
  }

  function setupExcelInteractions() {
    const editor = $('#editor');
    if (!editor) return;

    const container = editor.querySelector('.excel-spreadsheet-container');
    if (!container) return;

    $('#editorWrap')?.classList.add('is-excel-mode');
    editor.classList.add('excel-view-mode');

    // Issue 7 & 9: Lock editor canvas so whole sheet cannot be deleted by freeform selection
    editor.contentEditable = 'false';
    container.contentEditable = 'false';

    const formulaInput = container.querySelector('.excel-formula-input');
    const coordBox = container.querySelector('.excel-coord-box');

    const syncExcelNotesVisibility = (activeCell) => {
      const activeCoord = activeCell?.dataset?.coord;
      container.querySelectorAll('.excel-floating-note').forEach(note => {
        const targetCoord = note.getAttribute('data-target-coord');
        if (activeCoord && targetCoord === activeCoord) {
          note.style.display = 'block';
          if (!note._hasBeenDragged && activeCell) {
            const cRect = activeCell.getBoundingClientRect();
            const pRect = container.getBoundingClientRect();
            if (cRect.width > 0 && cRect.height > 0) {
              const leftPos = Math.max(10, Math.round(cRect.left - pRect.left + container.scrollLeft + cRect.width + 10));
              const topPos = Math.max(10, Math.round(cRect.top - pRect.top + container.scrollTop));
              note.style.left = leftPos + 'px';
              note.style.top = topPos + 'px';
            }
          }
        } else {
          note.style.display = 'none';
        }
      });
    };
    container._syncExcelNotesVisibility = syncExcelNotesVisibility;

    const attachCellSync = (td) => {
      if (td._excelSynced) return;
      td._excelSynced = true;

      td.addEventListener('focus', () => {
        window._activeExcelCell = td;
        container.querySelectorAll('td.excel-cell-focus').forEach(c => c.classList.remove('excel-cell-focus'));
        td.classList.add('excel-cell-focus');
        if (window._activeExcelFontFamily && !td.style.fontFamily) {
          td.style.fontFamily = window._activeExcelFontFamily;
        }
        if (formulaInput) formulaInput.value = td.textContent || '';
        if (coordBox) coordBox.value = td.dataset.coord || 'A1';
        syncExcelNotesVisibility(td);
      });

      td.addEventListener('blur', () => {
        td.classList.remove('excel-cell-focus');
      });

      td.addEventListener('input', () => {
        if (window._activeExcelFontFamily && !td.style.fontFamily) {
          td.style.fontFamily = window._activeExcelFontFamily;
        }
        if (formulaInput && window._activeExcelCell === td) {
          formulaInput.value = td.textContent || '';
        }
        window.DocFlow.Editor?.notifyChange();
        updateExcelChartPositions(container);
      });

      td.addEventListener('keydown', e => {
        // Tab / Shift+Tab Navigation
        if (e.key === 'Tab') {
          e.preventDefault();
          if (e.shiftKey) {
            const prev = td.previousElementSibling;
            if (prev && prev.tagName === 'TD') {
              prev.focus();
            } else {
              const prevTr = td.closest('tr')?.previousElementSibling;
              const tds = prevTr?.querySelectorAll('td');
              if (tds && tds.length) tds[tds.length - 1].focus();
            }
          } else {
            const next = td.nextElementSibling;
            if (next && next.tagName === 'TD') {
              next.focus();
            } else {
              const nextTr = td.closest('tr')?.nextElementSibling;
              const firstTd = nextTr?.querySelector('td');
              if (firstTd) firstTd.focus();
            }
          }
          return;
        }

        // Enter: evaluate formula if starts with '=', else move to next row
        if (e.key === 'Enter') {
          e.preventDefault();
          const text = (td.textContent || '').trim();
          const formVal = (formulaInput?.value || '').trim();
          const expr = text.startsWith('=') ? text : (formVal.startsWith('=') ? formVal : null);

          if (expr) {
            const table = td.closest('table') || container.querySelector('.excel-grid-table');
            const result = evaluateFormulaExpression(expr, table);
            // Problem 1.7 & 1.8: Put formula answer in front/next cell
            const frontCell = td.nextElementSibling && td.nextElementSibling.tagName === 'TD' ? td.nextElementSibling : td;
            frontCell.textContent = String(result);
            frontCell.focus();
            window._activeExcelCell = frontCell;
            if (coordBox) coordBox.value = frontCell.dataset.coord || '';
            if (formulaInput) formulaInput.value = String(result);
            window.DocFlow.Editor?.notifyChange();
            updateExcelChartPositions(container);
            showToast(`Formula evaluated: ${result}`, 'success');
          } else {
            const tr = td.closest('tr');
            const nextTr = tr?.nextElementSibling;
            if (nextTr) {
              const target = nextTr.children[td.cellIndex] || nextTr.querySelector('td');
              if (target && target.tagName === 'TD') {
                target.focus();
              }
            }
          }
          return;
        }

        // Arrow Navigation (Problem 1.6)
        if (e.key === 'ArrowDown') {
          const tr = td.closest('tr');
          const nextTr = tr?.nextElementSibling;
          if (nextTr) {
            const target = nextTr.children[td.cellIndex] || nextTr.querySelector('td');
            if (target && target.tagName === 'TD') {
              e.preventDefault();
              target.focus();
            }
          }
        } else if (e.key === 'ArrowUp') {
          const tr = td.closest('tr');
          const prevTr = tr?.previousElementSibling;
          if (prevTr) {
            const target = prevTr.children[td.cellIndex] || prevTr.querySelector('td');
            if (target && target.tagName === 'TD') {
              e.preventDefault();
              target.focus();
            }
          }
        } else if (e.key === 'ArrowRight') {
          const sel = window.getSelection();
          let isAtEnd = !td.textContent || !td.textContent.trim();
          if (!isAtEnd && sel && sel.rangeCount) {
            const r = sel.getRangeAt(0);
            if (r.collapsed) {
              const postR = r.cloneRange();
              postR.selectNodeContents(td);
              postR.setStart(r.endContainer, r.endOffset);
              isAtEnd = postR.toString().length === 0;
            }
          }
          if (isAtEnd) {
            const next = td.nextElementSibling;
            if (next && next.tagName === 'TD') {
              e.preventDefault();
              next.focus();
            }
          }
        } else if (e.key === 'ArrowLeft') {
          const sel = window.getSelection();
          let isAtStart = !td.textContent || !td.textContent.trim();
          if (!isAtStart && sel && sel.rangeCount) {
            const r = sel.getRangeAt(0);
            if (r.collapsed) {
              const preR = r.cloneRange();
              preR.selectNodeContents(td);
              preR.setEnd(r.startContainer, r.startOffset);
              isAtStart = preR.toString().length === 0;
            }
          }
          if (isAtStart) {
            const prev = td.previousElementSibling;
            if (prev && prev.tagName === 'TD') {
              e.preventDefault();
              prev.focus();
            }
          }
        }
      });
    };

    container.querySelectorAll('.excel-grid-table td').forEach(attachCellSync);

    const table = container.querySelector('.excel-grid-table');
    if (table && !table._hdrListeners) {
      table._hdrListeners = true;
      table.addEventListener('click', e => {
        const rowHdr = e.target.closest('.excel-row-hdr');
        if (rowHdr) {
          const tr = rowHdr.closest('tr');
          if (tr) {
            const isMulti = e.ctrlKey || e.metaKey;
            if (!isMulti && !e.shiftKey) {
              table.querySelectorAll('td.excel-cell-selected').forEach(c => {
                c.classList.remove('excel-cell-selected', 'excel-sel-top', 'excel-sel-bottom', 'excel-sel-left', 'excel-sel-right');
              });
              table.querySelectorAll('tr.excel-row-selected, th.excel-row-selected, th.excel-col-selected, td.excel-row-selected, td.excel-col-selected').forEach(el => {
                el.classList.remove('excel-row-selected', 'excel-col-selected');
              });
            }
            const isSelected = isMulti ? tr.classList.toggle('excel-row-selected') : true;
            tr.classList.toggle('excel-row-selected', isSelected);
            rowHdr.classList.toggle('excel-row-selected', isSelected);
            tr.querySelectorAll('td').forEach(td => {
              td.classList.toggle('excel-cell-selected', isSelected);
              td.classList.toggle('excel-row-selected', isSelected);
            });
            const firstTd = tr.querySelector('td');
            if (firstTd && isSelected) {
              firstTd.focus();
              window._activeExcelCell = firstTd;
              if (coordBox) coordBox.value = firstTd.dataset.coord || 'A1';
              if (formulaInput) formulaInput.value = firstTd.textContent || '';
              syncExcelNotesVisibility(firstTd);
            }
            window.DocFlow.Editor?.updateToolbarState?.();
          }
          return;
        }

        const colHdr = e.target.closest('.excel-col-hdr');
        if (colHdr) {
          const tr = colHdr.parentElement;
          const idx = Array.from(tr.children).indexOf(colHdr);
          const isMulti = e.ctrlKey || e.metaKey;
          if (!isMulti && !e.shiftKey) {
            table.querySelectorAll('td.excel-cell-selected').forEach(c => {
              c.classList.remove('excel-cell-selected', 'excel-sel-top', 'excel-sel-bottom', 'excel-sel-left', 'excel-sel-right');
            });
            table.querySelectorAll('tr.excel-row-selected, th.excel-row-selected, th.excel-col-selected, td.excel-row-selected, td.excel-col-selected').forEach(el => {
              el.classList.remove('excel-row-selected', 'excel-col-selected');
            });
          }
          const isSelected = isMulti ? colHdr.classList.toggle('excel-col-selected') : true;
          colHdr.classList.toggle('excel-col-selected', isSelected);
          table.querySelectorAll('tbody tr').forEach(row => {
            const cell = row.children[idx];
            if (cell && cell.tagName === 'TD') {
              cell.classList.toggle('excel-cell-selected', isSelected);
              cell.classList.toggle('excel-col-selected', isSelected);
            }
          });
          const firstTd = table.querySelector(`tbody tr td:nth-child(${idx + 1})`);
          if (firstTd && isSelected) {
            firstTd.focus();
            window._activeExcelCell = firstTd;
            if (coordBox) coordBox.value = firstTd.dataset.coord || 'A1';
            if (formulaInput) formulaInput.value = firstTd.textContent || '';
            syncExcelNotesVisibility(firstTd);
          }
          window.DocFlow.Editor?.updateToolbarState?.();
          return;
        }
      });

      let isSelecting = false;
      let startCell = null;

      // Mouse Selection (Hold Ctrl for multi-cell click selection)
      table.addEventListener('mousedown', e => {
        const td = e.target.closest('td');
        if (!td) return;

        // Clear lingering full column/row header selections if user clicks directly on cells
        if (table.querySelector('th.excel-col-selected, tr.excel-row-selected, th.excel-row-selected')) {
          table.querySelectorAll('tr.excel-row-selected, th.excel-row-selected, th.excel-col-selected, td.excel-row-selected, td.excel-col-selected').forEach(el => {
            el.classList.remove('excel-row-selected', 'excel-col-selected');
          });
          table.querySelectorAll('td.excel-cell-selected').forEach(c => {
            if (c !== td) c.classList.remove('excel-cell-selected');
          });
        }

        if (e.ctrlKey || e.metaKey) {
          td.classList.toggle('excel-cell-selected');
          window._activeExcelCell = td;
          if (coordBox) coordBox.value = td.dataset.coord || 'A1';
          if (formulaInput) formulaInput.value = td.textContent || '';
          syncExcelNotesVisibility(td);
          window.DocFlow.Editor?.updateToolbarState?.();
          return;
        }

        if (!e.shiftKey) {
          table.querySelectorAll('td.excel-cell-selected').forEach(c => {
            c.classList.remove('excel-cell-selected', 'excel-sel-top', 'excel-sel-bottom', 'excel-sel-left', 'excel-sel-right');
          });
          table.querySelectorAll('tr.excel-row-selected, th.excel-col-selected, th.excel-row-selected, td.excel-col-selected, td.excel-row-selected').forEach(el => {
            el.classList.remove('excel-row-selected', 'excel-col-selected');
          });
        }
        isSelecting = true;
        startCell = td;
        td.classList.add('excel-cell-selected');
        window._activeExcelCell = td;
        if (coordBox) coordBox.value = td.dataset.coord || 'A1';
        if (formulaInput) formulaInput.value = td.textContent || '';
        syncExcelNotesVisibility(td);
        if (!e.shiftKey && !e.ctrlKey && !e.metaKey && !document.body.classList.contains('reading-mode')) {
          td.contentEditable = 'true';
          td.focus();
        } else if (document.body.classList.contains('reading-mode')) {
          td.contentEditable = 'false';
        }
        window.DocFlow.Editor?.updateToolbarState?.();
      });

      table.addEventListener('mouseover', e => {
        if (!isSelecting || !startCell) return;
        const currentTd = e.target.closest('td');
        if (!currentTd) return;

        const startTr = startCell.closest('tr');
        const currTr = currentTd.closest('tr');
        if (!startTr || !currTr) return;

        const minR = Math.min(startTr.rowIndex, currTr.rowIndex);
        const maxR = Math.max(startTr.rowIndex, currTr.rowIndex);
        const minC = Math.min(startCell.cellIndex, currentTd.cellIndex);
        const maxC = Math.max(startCell.cellIndex, currentTd.cellIndex);

        table.querySelectorAll('tbody tr').forEach(r => {
          if (r.rowIndex >= minR && r.rowIndex <= maxR) {
            Array.from(r.children).forEach(c => {
              if (c.tagName === 'TD') {
                if (c.cellIndex >= minC && c.cellIndex <= maxC) {
                  c.classList.add('excel-cell-selected');
                } else if (!e.shiftKey) {
                  c.classList.remove('excel-cell-selected');
                }
              }
            });
          } else if (!e.shiftKey) {
            r.querySelectorAll('td').forEach(c => c.classList.remove('excel-cell-selected'));
          }
        });
      });

      window.addEventListener('mouseup', () => {
        if (isSelecting) {
          isSelecting = false;
          window.DocFlow.Editor?.updateToolbarState?.();
        }
      });

      // Mobile long-press multi-cell / row / col selection (Issue 4)
      let touchTimer = null;
      let touchStartX = 0;
      let touchStartY = 0;
      let touchTarget = null;

      table.addEventListener('touchstart', e => {
        if (window._dfPinchZooming || e.touches.length !== 1) {
          clearTimeout(touchTimer);
          touchTimer = null;
          return;
        }
        const touch = e.touches[0];
        touchStartX = touch.clientX;
        touchStartY = touch.clientY;
        touchTarget = e.target.closest('td, th.excel-row-hdr, th.excel-col-hdr');
        if (!touchTarget) return;

        clearTimeout(touchTimer);
        touchTimer = setTimeout(() => {
          if (!touchTarget) return;
          if (navigator.vibrate) {
            try { navigator.vibrate(40); } catch (_) { }
          }
          if (touchTarget.tagName === 'TD') {
            if (table.querySelector('th.excel-col-selected, tr.excel-row-selected, th.excel-row-selected')) {
              table.querySelectorAll('tr.excel-row-selected, th.excel-row-selected, th.excel-col-selected, td.excel-row-selected, td.excel-col-selected').forEach(el => {
                el.classList.remove('excel-row-selected', 'excel-col-selected');
              });
              table.querySelectorAll('td.excel-cell-selected').forEach(c => {
                if (c !== touchTarget) c.classList.remove('excel-cell-selected');
              });
            }
            const isSel = touchTarget.classList.toggle('excel-cell-selected');
            window._activeExcelCell = touchTarget;
            if (coordBox) coordBox.value = touchTarget.dataset.coord || 'A1';
            if (formulaInput) formulaInput.value = touchTarget.textContent || '';
            syncExcelNotesVisibility(touchTarget);
            showToast(`Cell ${touchTarget.dataset.coord || ''} ${isSel ? 'selected' : 'unselected'}`, 'info');
          } else if (touchTarget.classList.contains('excel-row-hdr')) {
            const tr = touchTarget.closest('tr');
            if (tr) {
              const isSel = tr.classList.toggle('excel-row-selected');
              tr.querySelectorAll('td').forEach(c => c.classList.toggle('excel-cell-selected', isSel));
              showToast(`Row ${touchTarget.textContent.trim()} ${isSel ? 'selected' : 'unselected'}`, 'info');
            }
          } else if (touchTarget.classList.contains('excel-col-hdr')) {
            const tr = touchTarget.parentElement;
            const idx = Array.from(tr.children).indexOf(touchTarget);
            const isSel = touchTarget.classList.toggle('excel-col-selected');
            table.querySelectorAll('tbody tr').forEach(row => {
              const cell = row.children[idx];
              if (cell && cell.tagName === 'TD') cell.classList.toggle('excel-cell-selected', isSel);
            });
            showToast(`Column ${touchTarget.textContent.trim()} ${isSel ? 'selected' : 'unselected'}`, 'info');
          }
        }, 420);
      }, { passive: true });

      table.addEventListener('touchmove', e => {
        if (!touchTarget || !touchTimer) return;
        const touch = e.touches[0];
        if (Math.abs(touch.clientX - touchStartX) > 12 || Math.abs(touch.clientY - touchStartY) > 12) {
          clearTimeout(touchTimer);
          touchTimer = null;
        }
      }, { passive: true });

      table.addEventListener('touchend', () => {
        clearTimeout(touchTimer);
        touchTimer = null;
      });

      table.addEventListener('touchcancel', () => {
        clearTimeout(touchTimer);
        touchTimer = null;
      });
    }

    if (formulaInput && !formulaInput._excelSynced) {
      formulaInput._excelSynced = true;
      formulaInput.addEventListener('input', () => {
        if (window._activeExcelCell) {
          window._activeExcelCell.textContent = formulaInput.value;
          window.DocFlow.Editor?.notifyChange();
        }
      });
      formulaInput.addEventListener('keydown', e => {
        if (e.key === 'Enter') {
          e.preventDefault();
          const cell = window._activeExcelCell || document.querySelector('.excel-grid-table td.excel-cell-selected');
          if (!cell) return;
          const expr = (formulaInput.value || '').trim();
          if (expr.startsWith('=')) {
            const table = cell.closest('table') || document.querySelector('.excel-grid-table');
            const result = evaluateFormulaExpression(expr, table);
            const frontCell = cell.nextElementSibling && cell.nextElementSibling.tagName === 'TD' ? cell.nextElementSibling : cell;
            frontCell.textContent = String(result);
            frontCell.focus();
            window._activeExcelCell = frontCell;
            if (coordBox) coordBox.value = frontCell.dataset.coord || '';
            formulaInput.value = String(result);
            window.DocFlow.Editor?.notifyChange();
            showToast(`Formula evaluated: ${result}`, 'success');
          } else {
            cell.textContent = formulaInput.value;
            cell.focus();
            window.DocFlow.Editor?.notifyChange();
          }
        }
      });
    }

    if (coordBox && !coordBox._excelSynced) {
      coordBox._excelSynced = true;
      coordBox.addEventListener('keydown', e => {
        if (e.key === 'Enter') {
          e.preventDefault();
          jumpToExcelCoord(container, coordBox.value);
        }
      });
      coordBox.addEventListener('change', () => {
        jumpToExcelCoord(container, coordBox.value);
      });
    }

    container.querySelectorAll('.excel-jump-btn').forEach(btn => {
      if (btn._excelSynced) return;
      btn._excelSynced = true;
      btn.addEventListener('click', e => {
        e.stopPropagation();
        const type = btn.dataset.jump;
        if (type === 'home') {
          jumpToExcelCoord(container, 'A1');
        } else if (type === 'end') {
          jumpToExcelCoord(container, 'XFD1048576');
        }
      });
    });

    if (!container._deletionProtected) {
      container._deletionProtected = true;

      const getSelectedExcelCells = () => {
        const table = container.querySelector('.excel-grid-table');
        if (!table) return [];
        const cells = Array.from(table.querySelectorAll('td.excel-cell-selected, tr.excel-row-selected td, td.excel-col-selected'));
        if (cells.length > 0) return Array.from(new Set(cells));
        if (window._activeExcelCell && document.body.contains(window._activeExcelCell)) return [window._activeExcelCell];
        return [];
      };

      const copySelectedToClipboard = async () => {
        const table = container.querySelector('.excel-grid-table');
        if (!table) return '';
        const cells = getSelectedExcelCells();
        if (cells.length === 0) return '';

        let minR = Infinity, maxR = -Infinity, minC = Infinity, maxC = -Infinity;
        cells.forEach(c => {
          const r = c.closest('tr')?.rowIndex || 0;
          const col = c.cellIndex;
          if (r < minR) minR = r;
          if (r > maxR) maxR = r;
          if (col < minC) minC = col;
          if (col > maxC) maxC = col;
        });

        const rows = [];
        for (let r = minR; r <= maxR; r++) {
          const rowCells = [];
          const tr = table.rows[r];
          for (let c = minC; c <= maxC; c++) {
            const cell = tr?.cells[c];
            rowCells.push((cell && cell.tagName === 'TD') ? cell.textContent.trim() : '');
          }
          rows.push(rowCells.join('\t'));
        }
        const tsv = rows.join('\n');
        window.DocFlow?.ImageManager?.clearCopiedVisual?.();
        try {
          await navigator.clipboard.writeText(tsv);
        } catch (_) {
          const ta = document.createElement('textarea');
          ta.value = tsv;
          ta.style.position = 'fixed';
          ta.style.opacity = '0';
          document.body.appendChild(ta);
          ta.select();
          document.execCommand('copy');
          ta.remove();
        }
        return tsv;
      };

      const pasteFromClipboard = async (textData = null) => {
        const im = window.DocFlow?.ImageManager;
        if (textData === null && im?.extractCopiedVisualHtml && im?.insertVisualCloneAtDestination) {
          const clipRes = window.DocFlow?.readClipboardPayload
            ? await window.DocFlow.readClipboardPayload()
            : { rawHtml: '', rawPlain: '', clipAvailable: false };
          const visualHtml = im.extractCopiedVisualHtml(
            clipRes.clipAvailable
              ? { getData: t => (t === 'text/html' ? clipRes.rawHtml : (t === 'text/plain' ? clipRes.rawPlain : '')) }
              : null
          );
          if (visualHtml && im.insertVisualCloneAtDestination(visualHtml, container)) {
            return;
          }
          if (clipRes.clipAvailable && clipRes.rawPlain) {
            textData = clipRes.rawPlain;
          }
        }
        const table = container.querySelector('.excel-grid-table');
        if (!table) return;
        let tsv = textData;
        if (tsv === null) {
          try {
            tsv = await navigator.clipboard.readText();
          } catch (_) {
            return;
          }
        }
        if (!tsv || typeof tsv !== 'string') return;

        let startCell = window._activeExcelCell;
        if (!startCell || !document.body.contains(startCell)) {
          startCell = table.querySelector('td.excel-cell-selected') || table.querySelector('tbody td');
        }
        if (!startCell) return;

        window.DocFlow.Editor?.saveSnapshot?.(true);

        const startR = startCell.closest('tr')?.rowIndex || 1;
        const startC = startCell.cellIndex;
        const rawLines = tsv.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
        const parsedRows = rawLines.map(l => l.split('\t'));
        if (parsedRows.length > 1 && parsedRows[parsedRows.length - 1].length === 1 && !parsedRows[parsedRows.length - 1][0]) {
          parsedRows.pop();
        }

        let maxColsInPaste = 1;
        parsedRows.forEach(cols => {
          if (cols.length > maxColsInPaste) maxColsInPaste = cols.length;
        });

        const neededRows = startR + parsedRows.length;
        const neededCols = startC + maxColsInPaste;

        // Auto-expand columns if needed (Issue 1.4: beyond 50x50 auto expand)
        const theadRow = table.querySelector('thead tr');
        let currentCols = theadRow ? theadRow.children.length : 1;
        while (currentCols < neededCols) {
          let colLetter = '';
          let temp = currentCols;
          while (temp > 0) {
            let rem = (temp - 1) % 26;
            colLetter = String.fromCharCode(65 + rem) + colLetter;
            temp = Math.floor((temp - 1) / 26);
          }
          const th = document.createElement('th');
          th.className = 'excel-col-hdr';
          th.contentEditable = 'false';
          th.textContent = colLetter;
          theadRow.appendChild(th);

          table.querySelectorAll('tbody tr').forEach(tr => {
            const td = document.createElement('td');
            td.contentEditable = 'true';
            tr.appendChild(td);
            attachCellSync(td);
          });
          currentCols++;
        }

        // Auto-expand rows if needed (Issue 1.4: beyond 50x50 auto expand)
        let currentRows = table.rows.length;
        const tbody = table.querySelector('tbody') || table;
        while (currentRows < neededRows) {
          const newTr = document.createElement('tr');
          const rowHdr = document.createElement('th');
          rowHdr.className = 'excel-row-hdr';
          rowHdr.contentEditable = 'false';
          rowHdr.textContent = currentRows;
          newTr.appendChild(rowHdr);

          for (let c = 1; c < currentCols; c++) {
            const td = document.createElement('td');
            td.contentEditable = 'true';
            newTr.appendChild(td);
            attachCellSync(td);
          }
          tbody.appendChild(newTr);
          currentRows++;
        }

        parsedRows.forEach((cols, rOffset) => {
          const targetRow = table.rows[startR + rOffset];
          if (targetRow) {
            cols.forEach((val, cOffset) => {
              const targetTd = targetRow.cells[startC + cOffset];
              if (targetTd && targetTd.tagName === 'TD') {
                targetTd.textContent = val.trim();
              }
            });
          }
        });

        if (formulaInput && window._activeExcelCell) {
          formulaInput.value = window._activeExcelCell.textContent || '';
        }
        window.DocFlow.Editor?.notifyChange();
        window.DocFlow.Editor?.saveSnapshot?.(true);
        showToast(`Pasted clipboard data (${parsedRows.length}×${maxColsInPaste} cells) into spreadsheet`, 'success');
      };

      container.addEventListener('copy', e => {
        if (window.DocFlow?.ImageManager?.getSelectedImage?.() || window.DocFlow?.ImageManager?.getSelectedLine?.()) return;
        if (document.activeElement === formulaInput || document.activeElement === coordBox) return;
        const cells = getSelectedExcelCells();
        if (cells.length > 0) {
          e.preventDefault();
          copySelectedToClipboard().then(() => showToast(`Copied ${cells.length} cells`, 'info'));
        }
      });

      container.addEventListener('cut', e => {
        if (document.body.classList.contains('reading-mode')) { e.preventDefault(); return; }
        if (window.DocFlow?.ImageManager?.getSelectedImage?.() || window.DocFlow?.ImageManager?.getSelectedLine?.()) return;
        if (e.target.closest?.('.excel-note-body, .doc-note-body, .doc-shape-text-editor, .doc-note-title')) return;
        if (document.activeElement === formulaInput || document.activeElement === coordBox) return;
        const cells = getSelectedExcelCells();
        if (cells.length > 0) {
          e.preventDefault();
          copySelectedToClipboard().then(() => {
            cells.forEach(c => { c.textContent = ''; });
            if (formulaInput && window._activeExcelCell) formulaInput.value = '';
            window.DocFlow.Editor?.notifyChange();
            showToast(`Cut ${cells.length} cells`, 'info');
          });
        }
      });

      container.addEventListener('paste', e => {
        if (document.body.classList.contains('reading-mode')) { e.preventDefault(); return; }
        if (window.DocFlow?.ImageManager?.isPasteEventHandled?.(e) || e.defaultPrevented) return;
        if (window.DocFlow?.ImageManager?.tryHandleVisualPaste?.(e)) return;
        if (e.target.closest?.('.excel-note-body, .doc-note-body, .doc-shape-text-editor, .doc-note-title')) return;
        if (document.activeElement === formulaInput || document.activeElement === coordBox) return;
        const clipData = e.clipboardData?.getData('text/plain');
        if (clipData && (clipData.includes('\t') || clipData.includes('\n'))) {
          window.DocFlow?.ImageManager?.markPasteEventHandled?.(e);
          e.preventDefault();
          e.stopPropagation();
          pasteFromClipboard(clipData);
        }
      });

      container.addEventListener('keydown', e => {
        const noteOrShape = e.target.closest?.('.excel-note-body, .doc-note-body, .doc-shape-text-editor, .excel-floating-note, .doc-custom-note, .doc-note-title');
        if (noteOrShape) {
          if ((e.ctrlKey || e.metaKey) && (e.key === 'a' || e.key === 'A')) {
            e.preventDefault();
            e.stopPropagation();
            const editable = noteOrShape.isContentEditable ? noteOrShape : (noteOrShape.querySelector?.('.excel-note-body, .doc-note-body, [contenteditable="true"]') || noteOrShape);
            if (editable) {
              const range = document.createRange();
              range.selectNodeContents(editable);
              const sel = window.getSelection();
              sel.removeAllRanges();
              sel.addRange(range);
            }
          }
          return; // Allow Backspace, Delete, Enter, Undo, Redo, typing freely in notes & shapes
        }

        if ((e.ctrlKey || e.metaKey) && (e.key === 'a' || e.key === 'A')) {
          if (document.activeElement === formulaInput || document.activeElement === coordBox) {
            return;
          }
          e.preventDefault();
          e.stopPropagation();
          const table = container.querySelector('.excel-grid-table');
          if (table) {
            const allTds = Array.from(table.querySelectorAll('tbody td'));
            const currentlySelected = table.querySelectorAll('td.excel-cell-selected');
            const contentCells = allTds.filter(c => c.textContent.trim().length > 0);

            // If some cells are selected and not all, or on 2nd Ctrl+A -> select ALL cells
            const shouldSelectAll = (currentlySelected.length > 0 && currentlySelected.length < allTds.length && currentlySelected.length >= contentCells.length);

            table.querySelectorAll('th').forEach(th => th.classList.remove('excel-row-selected', 'excel-col-selected'));
            table.querySelectorAll('tr').forEach(tr => tr.classList.remove('excel-row-selected'));
            table.querySelectorAll('td').forEach(td => {
              td.classList.remove('excel-cell-selected', 'excel-sel-top', 'excel-sel-bottom', 'excel-sel-left', 'excel-sel-right');
            });

            if (shouldSelectAll || contentCells.length === 0) {
              allTds.forEach(c => c.classList.add('excel-cell-selected'));
              window._activeExcelCell = allTds[0];
              showToast(`All ${allTds.length} spreadsheet cells selected`, 'info');
            } else {
              let minR = Math.min(...contentCells.map(c => c.closest('tr').rowIndex));
              let maxR = Math.max(...contentCells.map(c => c.closest('tr').rowIndex));
              let minC = Math.min(...contentCells.map(c => c.cellIndex));
              let maxC = Math.max(...contentCells.map(c => c.cellIndex));

              table.querySelectorAll('tbody tr').forEach(r => {
                if (r.rowIndex >= minR && r.rowIndex <= maxR) {
                  Array.from(r.children).forEach(c => {
                    if (c.tagName === 'TD' && c.cellIndex >= minC && c.cellIndex <= maxC) {
                      c.classList.add('excel-cell-selected');
                      if (r.rowIndex === minR) c.classList.add('excel-sel-top');
                      if (r.rowIndex === maxR) c.classList.add('excel-sel-bottom');
                      if (c.cellIndex === minC) c.classList.add('excel-sel-left');
                      if (c.cellIndex === maxC) c.classList.add('excel-sel-right');
                    }
                  });
                }
              });
              window._activeExcelCell = contentCells[0] || allTds[0];
              showToast('Spreadsheet content area selected (Excel perimeter border)', 'info');
            }
            window.DocFlow.Editor?.updateToolbarState?.();
          }
        } else if ((e.ctrlKey || e.metaKey) && (e.key === 'c' || e.key === 'C')) {
          if (window.DocFlow?.ImageManager?.getSelectedImage?.() || window.DocFlow?.ImageManager?.getSelectedLine?.()) return;
          if (document.activeElement === formulaInput || document.activeElement === coordBox) return;
          const cells = getSelectedExcelCells();
          if (cells.length > 0) {
            e.preventDefault();
            copySelectedToClipboard().then(() => showToast(`Copied ${cells.length} cells`, 'info'));
          }
        } else if ((e.ctrlKey || e.metaKey) && (e.key === 'x' || e.key === 'X')) {
          if (window.DocFlow?.ImageManager?.getSelectedImage?.() || window.DocFlow?.ImageManager?.getSelectedLine?.()) return;
          if (document.body.classList.contains('reading-mode')) { e.preventDefault(); return; }
          if (document.activeElement === formulaInput || document.activeElement === coordBox) return;
          const cells = getSelectedExcelCells();
          if (cells.length > 0) {
            e.preventDefault();
            copySelectedToClipboard().then(() => {
              cells.forEach(c => { c.textContent = ''; });
              if (formulaInput && window._activeExcelCell) formulaInput.value = '';
              window.DocFlow.Editor?.notifyChange();
              showToast(`Cut ${cells.length} cells`, 'info');
            });
          }
        } else if ((e.ctrlKey || e.metaKey) && (e.key === 'v' || e.key === 'V')) {
          if (document.body.classList.contains('reading-mode')) { e.preventDefault(); return; }
          if (document.activeElement === formulaInput || document.activeElement === coordBox) return;
          e.preventDefault();
          pasteFromClipboard();
        } else if (e.key === 'Backspace' || e.key === 'Delete') {
          if (window.DocFlow?.ImageManager?.getSelectedImage?.() || window.DocFlow?.ImageManager?.getSelectedLine?.()) return;
          if (document.body.classList.contains('reading-mode')) { e.preventDefault(); return; }
          if (document.activeElement === formulaInput || document.activeElement === coordBox) return;
          const cells = getSelectedExcelCells();
          if (cells.length > 1 || (cells.length === 1 && document.activeElement !== cells[0])) {
            e.preventDefault();
            cells.forEach(c => { c.textContent = ''; });
            if (formulaInput && window._activeExcelCell) formulaInput.value = '';
            window.DocFlow.Editor?.notifyChange();
            showToast(`Cleared ${cells.length} cells`, 'info');
          } else if (window._activeExcelCell && document.activeElement === window._activeExcelCell) {
            setTimeout(() => {
              if (formulaInput) formulaInput.value = window._activeExcelCell.textContent || '';
              window.DocFlow.Editor?.notifyChange();
            }, 0);
          }
        }
      });
    }

    if (!editor._focusLockedToExcel) {
      editor._focusLockedToExcel = true;
      editor.addEventListener('click', e => {
        if (editor.querySelector('.excel-spreadsheet-container')) {
          const isAllowed = e.target.closest(
            '.excel-spreadsheet-container, .doc-textarea-container, .doc-shape-container, .chart-render-wrapper, .excel-floating-note, .df-img-move-handle, .df-img-handle, .df-img-toolbar, .doc-table'
          );
          if (!isAllowed) {
            e.preventDefault();
            e.stopPropagation();
            if (window._activeExcelCell) {
              window._activeExcelCell.focus();
            } else {
              container.querySelector('td')?.focus();
            }
          }
        }
      });
    }

    // Sync notes that already exist in the container
    container.querySelectorAll('.excel-floating-note').forEach(note => {
      const coord = note.getAttribute('data-target-coord');
      if (coord) {
        const td = container.querySelector(`td[data-coord="${coord}"]`);
        if (td) td.classList.add('excel-has-note');
      }
      const closeBtn = note.querySelector('.excel-note-close-btn');
      if (closeBtn && !closeBtn._bound) {
        closeBtn._bound = true;
        closeBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          if (document.body.classList.contains('reading-mode')) return;
          const c = note.getAttribute('data-target-coord');
          note.remove();
          if (c) {
            const td = container.querySelector(`td[data-coord="${c}"]`);
            if (td) td.classList.remove('excel-has-note');
          }
          window.DocFlow.Editor?.notifyChange();
          window.DocFlow.Editor?.saveSnapshot?.(true);
          showToast('Cell note removed', 'info');
        });
      }
      const hdr = note.querySelector('.excel-note-header');
      if (hdr && !hdr._bound) {
        hdr._bound = true;
        let isDragging = false, dragX = 0, dragY = 0, initLeft = 0, initTop = 0;
        hdr.addEventListener('mousedown', (e) => {
          if (e.target.closest('.excel-note-close-btn, .doc-note-close-btn, .doc-note-title, .doc-note-icon, input, button')) return;
          e.preventDefault();
          isDragging = true;
          dragX = e.clientX;
          dragY = e.clientY;
          initLeft = parseInt(note.style.left, 10) || 0;
          initTop = parseInt(note.style.top, 10) || 0;
          const onMouseMove = (me) => {
            if (!isDragging) return;
            note._hasBeenDragged = true;
            note.style.left = (initLeft + (me.clientX - dragX)) + 'px';
            note.style.top = (initTop + (me.clientY - dragY)) + 'px';
          };
          const onMouseUp = () => {
            isDragging = false;
            document.removeEventListener('mousemove', onMouseMove);
            document.removeEventListener('mouseup', onMouseUp);
            window.DocFlow.Editor?.notifyChange();
          };
          document.addEventListener('mousemove', onMouseMove);
          document.addEventListener('mouseup', onMouseUp);
        });
      }
    });

    const currentCell = window._activeExcelCell || container.querySelector('td.excel-cell-selected');
    syncExcelNotesVisibility(currentCell);

    updateExcelChartPositions(container);
  }

  // Watermark Inner HTML Generator
  function buildWatermarkHtml(activeWm) {
    if (!activeWm || !activeWm.text || activeWm.text === 'none') return '';
    const text = activeWm.text;
    const angle = activeWm.angle !== undefined ? activeWm.angle : -35;
    const color = activeWm.color || 'rgba(148, 163, 184, 0.18)';
    const pos = activeWm.pos || 'center';
    const count = activeWm.count || '1';

    let alignStyle = 'align-items: center; justify-content: center;';
    if (pos === 'top') alignStyle = 'align-items: flex-start; justify-content: center; padding-top: 80px;';
    if (pos === 'bottom') alignStyle = 'align-items: flex-end; justify-content: center; padding-bottom: 80px;';

    const singleSpan = `<span contenteditable="false" style="font-size: 64px; font-weight: 800; color: ${color}; transform: rotate(${angle}deg); letter-spacing: 10px; text-transform: uppercase; margin: 20px; display: inline-block; pointer-events: none !important; user-select: none !important;">${escHtml(text)}</span>`;

    let inner = singleSpan;
    if (count === '2') {
      inner = `<div style="display:flex; flex-direction:column; justify-content:space-around; height:100%; width:100%; align-items:center;">${singleSpan}${singleSpan}</div>`;
    } else if (count === '4') {
      inner = `<div style="display:grid; grid-template-columns:1fr 1fr; grid-template-rows:1fr 1fr; height:100%; width:100%; place-items:center;">${singleSpan}${singleSpan}${singleSpan}${singleSpan}</div>`;
    } else if (count === 'repeat') {
      inner = `<div style="display:flex; flex-wrap:wrap; justify-content:space-around; align-content:space-around; height:100%; width:100%; opacity:0.85;">${singleSpan.repeat(8)}</div>`;
    }

    return inner;
  }

  // Ribbon Action Handlers
  function initRibbon() {
    // 1. Tab buttons
    $$('.ribbon-tab-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        switchRibbonTab(btn.dataset.ribbon);
      });
    });

    // 2. File Panel
    $('#ribbonNewBtn')?.addEventListener('click', () => openModal('#newDocModal'));
    $('#ribbonOpenBtn')?.addEventListener('click', () => $('#openBtn')?.click());
    $('#ribbonFilePrintBtn')?.addEventListener('click', triggerPrint);

    // File Panel Office Buttons (Word, Excel, PPT, PDF - Bug 2)
    $('#ribbonNewWordBtn')?.addEventListener('click', () => createNewDocDirect('docx', 'Untitled Word Document'));
    $('#ribbonNewExcelBtn')?.addEventListener('click', () => createNewDocDirect('xlsx', 'Workbook'));
    $('#ribbonNewPptBtn')?.addEventListener('click', () => createNewDocDirect('pptx', 'Presentation'));
    $('#ribbonNewPdfBtn')?.addEventListener('click', () => createNewDocDirect('pdf', 'Document'));

    // File Panel Save Dropdown (Bug 6: HTML, Text, Markdown, PDF, Merge PDFs, Print)
    const ribbonSaveDropdownBtn = $('#ribbonSaveDropdownBtn');
    const ribbonSaveDropdown = $('#ribbonSaveDropdown');
    if (ribbonSaveDropdownBtn && ribbonSaveDropdown) {
      ribbonSaveDropdownBtn.addEventListener('click', e => {
        e.stopPropagation();
        const wasOpen = ribbonSaveDropdown.classList.contains('show');
        if (window.DocFlow?.UI?.closeAllPopovers) window.DocFlow.UI.closeAllPopovers();
        if (!wasOpen) {
          if (window.DocFlow?.UI?.positionPopover) {
            window.DocFlow.UI.positionPopover(ribbonSaveDropdownBtn, ribbonSaveDropdown);
          } else {
            ribbonSaveDropdown.classList.add('show');
          }
        }
      });
    }

    $('#ribbonSaveDocx')?.addEventListener('click', () => {
      ribbonSaveDropdown?.classList.remove('show');
      window.DocFlow.FileIO?.saveAsDocx();
    });
    $('#ribbonSaveXlsx')?.addEventListener('click', () => {
      ribbonSaveDropdown?.classList.remove('show');
      window.DocFlow.FileIO?.saveAsXlsx();
    });
    $('#ribbonSavePptx')?.addEventListener('click', () => {
      ribbonSaveDropdown?.classList.remove('show');
      window.DocFlow.FileIO?.saveAsPptx();
    });
    $('#ribbonSaveHtml')?.addEventListener('click', () => {
      ribbonSaveDropdown?.classList.remove('show');
      window.DocFlow.FileIO?.saveAsHtml();
    });
    $('#ribbonSaveTxt')?.addEventListener('click', () => {
      ribbonSaveDropdown?.classList.remove('show');
      window.DocFlow.FileIO?.saveAsTxt();
    });
    $('#ribbonSaveMd')?.addEventListener('click', () => {
      ribbonSaveDropdown?.classList.remove('show');
      window.DocFlow.FileIO?.saveAsMarkdown();
    });
    $('#ribbonSavePdf')?.addEventListener('click', () => {
      ribbonSaveDropdown?.classList.remove('show');
      window.DocFlow.FileIO?.exportAsPdf();
    });
    $('#ribbonMergeBtn')?.addEventListener('click', () => {
      ribbonSaveDropdown?.classList.remove('show');
      openModal('#pdfMergeModal');
    });
    $('#ribbonPrintBtn')?.addEventListener('click', () => {
      ribbonSaveDropdown?.classList.remove('show');
      triggerPrint();
    });
    $('#readModePrintBtn')?.addEventListener('click', () => {
      triggerPrint();
    });

    // Auto-Save Toggle Button in File Panel
    $('#autoSaveToggleBtn')?.addEventListener('click', () => {
      autoSaveEnabled = !autoSaveEnabled;
      try {
        localStorage.setItem('df-autosave', autoSaveEnabled ? 'true' : 'false');
      } catch (e) { }
      updateAutoSaveUI();
      showToast(`Auto-Save is now ${autoSaveEnabled ? 'ON (5s timer)' : 'OFF'}`, autoSaveEnabled ? 'success' : 'info');
    });

    // Colorful Text Shadows Dropdown (first.txt Issue 2)
    const textShadowBtn = $('#textShadowBtn');
    const textShadowPopover = $('#textShadowPopover');
    if (textShadowBtn && textShadowPopover) {
      textShadowBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        if (textShadowPopover.classList.contains('show')) {
          textShadowPopover.classList.remove('show');
        } else {
          window.DocFlow.UI?.positionPopover?.(textShadowBtn, textShadowPopover);
          textShadowPopover.classList.add('show');
        }
      });
      $$('#textShadowPopover .spacing-opt-item[data-shadow]').forEach(item => {
        item.addEventListener('click', (e) => {
          e.stopPropagation();
          const shadowVal = item.dataset.shadow;
          textShadowPopover.classList.remove('show');
          window.DocFlow.Editor?.applyTextShadow?.(shadowVal);
        });
      });
    }

    $('#homePptShadowBtn')?.addEventListener('click', () => {
      window.DocFlow.Editor?.toggleTextShadow?.();
    });

    // 3. Insert Panel (Picture, Table, Charts, Symbols)
    $('#ribbonInsertChartBtn')?.addEventListener('click', () => {
      if (window.DocFlow.currentMode !== 'edit') {
        showToast('Open a document in edit mode first', 'info');
        return;
      }
      const excelContainer = document.querySelector('.excel-spreadsheet-container');
      const cells = excelContainer ? (window.DocFlow?.getSelectedExcelCells?.() || []) : [];
      const nums = cells.map(c => parseFloat(c.textContent.replace(/[^0-9.-]/g, ''))).filter(n => !isNaN(n));
      if (nums.length > 0) {
        if (chartSourceSelect) chartSourceSelect.value = 'selected';
        if (chartRangeWrap) chartRangeWrap.style.display = 'none';
        $('#chartValuesInput').value = nums.join(', ');
        showToast(`Loaded ${nums.length} values from selected cells`, 'info');
      }
      openModal('#chartModal');
    });
    const chartSourceSelect = $('#chartDataSourceSelect');
    const chartRangeWrap = $('#chartRangeWrap');
    const chartRangeInput = $('#chartRangeInput');
    const chartLoadRangeBtn = $('#chartLoadRangeBtn');

    chartSourceSelect?.addEventListener('change', () => {
      const mode = chartSourceSelect.value;
      if (chartRangeWrap) chartRangeWrap.style.display = (mode === 'customRange') ? 'block' : 'none';
      if (mode === 'selected') {
        const cells = window.DocFlow?.getSelectedExcelCells?.() || [];
        const nums = cells.map(c => parseFloat(c.textContent.replace(/[^0-9.-]/g, ''))).filter(n => !isNaN(n));
        if (nums.length > 0) {
          $('#chartValuesInput').value = nums.join(', ');
          showToast(`Loaded ${nums.length} values from selected cells`, 'info');
        } else {
          showToast('Select cells with numeric values in the spreadsheet first', 'info');
        }
      }
    });

    const extractValuesFromExcelRange = (query) => {
      const table = document.querySelector('.excel-grid-table');
      if (!table) return [];
      const q = query.trim().toUpperCase();
      const nums = [];

      if (q === 'SELECTED' || q === 'SELECTION') {
        const cells = window.DocFlow?.getSelectedExcelCells?.() || [];
        cells.forEach(td => {
          const val = parseFloat(td.textContent.replace(/[^0-9.-]/g, ''));
          if (!isNaN(val)) nums.push(val);
        });
        return nums;
      }

      // Cell range match e.g. A1:D5 or A2:A10
      const rangeMatch = q.match(/^([A-Z]+)(\d+)\s*(?:TO|:|-)\s*([A-Z]+)(\d+)$/i);
      if (rangeMatch) {
        const c1 = rangeMatch[1].charCodeAt(0) - 64;
        const r1 = parseInt(rangeMatch[2], 10);
        const c2 = rangeMatch[3].charCodeAt(0) - 64;
        const r2 = parseInt(rangeMatch[4], 10);
        for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
          const tr = table.rows[r];
          if (tr) {
            for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
              const td = tr.children[c];
              if (td && td.tagName === 'TD') {
                const val = parseFloat(td.textContent.replace(/[^0-9.-]/g, ''));
                if (!isNaN(val)) nums.push(val);
              }
            }
          }
        }
        return nums;
      }

      // Row range match e.g. "Row 2", "Row 2:4", "Rows 2-5", "2:5", "Row 2"
      const rowRangeMatch = q.match(/^(?:ROWS?\s*)?(\d+)(?:\s*(?:TO|:|-)\s*(\d+))?$/i);
      if (rowRangeMatch) {
        const r1 = parseInt(rowRangeMatch[1], 10);
        const r2 = rowRangeMatch[2] ? parseInt(rowRangeMatch[2], 10) : r1;
        for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
          const tr = table.rows[r];
          if (tr) {
            Array.from(tr.querySelectorAll('td')).forEach(td => {
              const val = parseFloat(td.textContent.replace(/[^0-9.-]/g, ''));
              if (!isNaN(val)) nums.push(val);
            });
          }
        }
        return nums;
      }

      // Column range match e.g. "Col B", "Column B", "Cols B:D", "B:D", "B"
      const colRangeMatch = q.match(/^(?:COL(?:UMN)?S?\s*)?([A-Z])(?:\s*(?:TO|:|-)\s*([A-Z]))?$/i);
      if (colRangeMatch) {
        const c1 = colRangeMatch[1].charCodeAt(0) - 64;
        const c2 = colRangeMatch[2] ? colRangeMatch[2].charCodeAt(0) - 64 : c1;
        Array.from(table.querySelectorAll('tbody tr')).forEach(tr => {
          for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
            const td = tr.children[c];
            if (td && td.tagName === 'TD') {
              const val = parseFloat(td.textContent.replace(/[^0-9.-]/g, ''));
              if (!isNaN(val)) nums.push(val);
            }
          }
        });
        return nums;
      }

      return [];
    };

    chartLoadRangeBtn?.addEventListener('click', () => {
      const q = chartRangeInput?.value || '';
      const nums = extractValuesFromExcelRange(q);
      if (nums.length > 0) {
        $('#chartValuesInput').value = nums.join(', ');
        showToast(`Extracted ${nums.length} values from ${q}`, 'success');
      } else {
        showToast(`Could not find numbers for range "${q}". Try e.g. Row 2 or Col B`, 'warning');
      }
    });

    $('#chartInsertBtn')?.addEventListener('click', insertChartIntoDocument);
    $('#chartCancelBtn')?.addEventListener('click', () => closeModal('#chartModal'));

    // Line Customization Modal Trigger (Issue 4)
    $('#ribbonInsertHrBtn')?.addEventListener('click', () => {
      window.DocFlow.Editor?.openLineModal();
    });

    // PPT Slide Dropdown & actions (Issue 4: Next Slide / Outside & Nested Slide / Inside)
    const pptSlideDropdownBtn = $('#ribbonInsertPptSlideBtn');
    const pptSlidePopover = $('#pptSlidePopover');
    if (pptSlideDropdownBtn && pptSlidePopover) {
      pptSlideDropdownBtn.addEventListener('click', e => {
        e.stopPropagation();
        if (!requirePptxExtensionAction()) return;
        const wasOpen = pptSlidePopover.classList.contains('show');
        if (window.DocFlow?.UI?.closeAllPopovers) window.DocFlow.UI.closeAllPopovers();
        if (!wasOpen) {
          if (window.DocFlow?.UI?.positionPopover) {
            window.DocFlow.UI.positionPopover(pptSlideDropdownBtn, pptSlidePopover);
          } else {
            pptSlidePopover.classList.add('show');
          }
        }
      });
    }

    $('#pptInsertNextSlideBtn')?.addEventListener('click', () => {
      $('#pptSlidePopover')?.classList.remove('show');
      if (!requirePptxExtensionAction()) return;
      insertPptSlide(false);
    });
    $('#pptInsertNestedSlideBtn')?.addEventListener('click', () => {
      $('#pptSlidePopover')?.classList.remove('show');
      if (!requirePptxExtensionAction()) return;
      insertPptSlide(true);
    });

    $('#ribbonInsertDateBtn')?.addEventListener('click', () => {
      if (window.DocFlow.currentMode !== 'edit') return;
      const now = new Date();
      const dateStr = now.toLocaleDateString(undefined, { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' }) + ' ' + now.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit', second: '2-digit' });
      const cell = getActiveTableCell();
      if (cell && cell.tagName === 'TD') {
        cell.textContent = dateStr;
        window._activeExcelCell = cell;
        const fi = $('#excelFormulaInput');
        if (fi) fi.value = dateStr;
        window.DocFlow.Editor?.notifyChange();
        showToast('Inserted current date into cell', 'success');
        restoreCellFocus(cell);
        return;
      }
      window.DocFlow.Editor?.insertHtmlAtCursor(dateStr + ' ');
      showToast('Inserted current date', 'info');
    });

    $('#ribbonInsertSymbolBtn')?.addEventListener('click', () => {
      if (window.DocFlow.currentMode !== 'edit') {
        showToast('Open a document in edit mode first', 'info');
        return;
      }
      openModal('#symbolModal');
    });

    // OneNote Checklist with auto-strikethrough toggle (Issue 3.d)
    $('#insertChecklistBtn')?.addEventListener('click', () => {
      if (window.DocFlow.currentMode !== 'edit') return;
      const checklistHtml = `<div class="onenote-checklist-item" style="display:flex;align-items:flex-start;gap:8px;margin:6px 0;"><input type="checkbox" class="onenote-checklist-checkbox" style="margin-top:4px;cursor:pointer;"><span class="onenote-checklist-text" contenteditable="true" style="outline:none;flex:1;">To-do item...</span></div><p><br></p>`;
      window.DocFlow.Editor?.insertHtmlAtCursor(checklistHtml);
      showToast('Inserted Interactive Checklist', 'info');
    });

    // Checklist auto-strikethrough when checked, remove strikethrough when unchecked (Issue 3.d)
    const handleCheckboxToggle = (e) => {
      if (document.body.classList.contains('reading-mode')) {
        e.preventDefault();
        return;
      }
      const cb = e.target.closest('input[type="checkbox"]');
      const activeContainer = document.body.classList.contains('docx-mode') ? document.getElementById('workspace') : document.getElementById('editor');
      if (!cb || !activeContainer?.contains(cb)) return;

      const isChecked = cb.checked;
      if (isChecked) {
        cb.setAttribute('checked', 'checked');
      } else {
        cb.removeAttribute('checked');
      }

      const item = cb.closest('.onenote-checklist-item, li, label, div, p');
      if (item) {
        item.classList.toggle('is-checked', isChecked);
        item.classList.toggle('checked', isChecked);
      }
      const textEl = cb.closest('.onenote-checklist-item')?.querySelector('.onenote-checklist-text') ||
        item?.querySelector('.onenote-checklist-text, .task-text, span') ||
        cb.nextElementSibling;
      if (textEl && textEl !== cb) {
        textEl.classList.toggle('checked', isChecked);
        if (isChecked) {
          textEl.style.textDecoration = 'line-through';
          textEl.style.opacity = '0.6';
        } else {
          textEl.style.textDecoration = 'none';
          textEl.style.opacity = '1';
        }
      }

      window.DocFlow.Editor?.notifyChange();
      window.DocFlow.Editor?.saveSnapshot?.(true);
      window.DocFlow.UI?.Tabs?.saveCurrent?.();
    };

    document.addEventListener('change', handleCheckboxToggle);
    document.addEventListener('click', (e) => {
      const activeContainer = document.body.classList.contains('docx-mode') ? document.getElementById('workspace') : document.getElementById('editor');
      if (e.target.matches?.('input[type="checkbox"]') && activeContainer?.contains(e.target)) {
        setTimeout(() => handleCheckboxToggle(e), 10);
      }
    });

    // Color palettes for interactive notes (Issue 3.e & 3.f: yellow, green, blue, pink, orange, purple)
    const NOTE_PALETTES = [
      { bg: '#fef9c3', border: '#facc15', header: '#854d0e' },
      { bg: '#dcfce7', border: '#86efac', header: '#166534' },
      { bg: '#e0f2fe', border: '#7dd3fc', header: '#075985' },
      { bg: '#fce7f3', border: '#f472b6', header: '#9d174d' },
      { bg: '#ffedd5', border: '#fdba74', header: '#9a3412' },
      { bg: '#f3e8ff', border: '#d8b4fe', header: '#6b21a8' }
    ];

    function applyNoteBackgroundColor(note, bodyColor, headerColor) {
      if (!note || !bodyColor) return;
      const body = note.querySelector('.doc-note-body, .excel-note-body');
      const hdr = note.querySelector('.doc-note-header, .excel-note-header');
      const title = note.querySelector('.doc-note-title');
      const icon = note.querySelector('.doc-note-icon, .fa-note-sticky');
      const closeBtn = note.querySelector('.doc-note-close-btn, .excel-note-close-btn');
      const hdrColorBtn = note.querySelector('.doc-note-header-color-btn');

      const getContrast = window.DocFlow?.getContrastColorForBackground || function (bg) {
        if (!bg || bg === 'none' || bg === 'transparent') return '#0f172a';
        let r = 255, g = 255, b = 255;
        if (bg.startsWith('#')) {
          let hex = bg.slice(1);
          if (hex.length === 3) hex = hex.split('').map(c => c + c).join('');
          if (hex.length >= 6) {
            r = parseInt(hex.substring(0, 2), 16) || 0;
            g = parseInt(hex.substring(2, 4), 16) || 0;
            b = parseInt(hex.substring(4, 6), 16) || 0;
          }
        } else if (bg.startsWith('rgb')) {
          const match = bg.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
          if (match) {
            r = parseInt(match[1], 10);
            g = parseInt(match[2], 10);
            b = parseInt(match[3], 10);
          }
        }
        const yiq = ((r * 299) + (g * 587) + (b * 114)) / 1000;
        return yiq >= 140 ? '#0f172a' : '#ffffff';
      };

      // 1. Change note body & outer container background
      note.style.setProperty('background-color', bodyColor, 'important');
      note.style.borderColor = bodyColor;
      note.style.borderLeft = `5px solid ${bodyColor}`;
      if (body) {
        body.style.setProperty('background-color', bodyColor, 'important');
      }

      // 2. Auto adapt body text color according to body background
      const bodyTextColor = getContrast(bodyColor);
      note.style.color = bodyTextColor;
      if (body) {
        body.style.color = bodyTextColor;
      }

      // 3. Header background color: use explicit headerColor if provided, otherwise matching tint
      let actualHeaderBg = headerColor;
      if (!actualHeaderBg) {
        actualHeaderBg = bodyTextColor === '#ffffff' ? 'rgba(0,0,0,0.22)' : 'rgba(0,0,0,0.07)';
      }

      if (hdr) {
        hdr.style.setProperty('background-color', actualHeaderBg, 'important');

        // Header text auto adapts contrast according to header background
        let effectiveHeaderBg = actualHeaderBg;
        if (actualHeaderBg.startsWith('rgba') || actualHeaderBg === 'transparent') {
          effectiveHeaderBg = bodyColor;
        }
        const headerTextColor = getContrast(effectiveHeaderBg);
        hdr.style.color = headerTextColor;
        hdr.style.borderBottom = headerTextColor === '#ffffff'
          ? '1px solid rgba(255,255,255,0.25)'
          : '1px solid rgba(0,0,0,0.12)';

        if (title) title.style.color = headerTextColor;
        if (icon) icon.style.color = headerTextColor;
        if (closeBtn) closeBtn.style.color = headerTextColor;
        if (hdrColorBtn) hdrColorBtn.style.color = headerTextColor;
      }

      // Sync color inputs
      const hiddenBodyColor = note.querySelector('.doc-note-hidden-color');
      if (hiddenBodyColor && bodyColor.startsWith('#')) hiddenBodyColor.value = bodyColor;
      const hiddenHdrColor = note.querySelector('.doc-note-hidden-header-color');
      if (hiddenHdrColor && headerColor && headerColor.startsWith('#')) hiddenHdrColor.value = headerColor;

      window.DocFlow.Editor?.notifyChange?.();
      window.DocFlow.UI?.Tabs?.saveCurrent?.();
    }
    window.DocFlow.applyNoteBackgroundColor = applyNoteBackgroundColor;

    function createInteractiveNoteElement() {
      const noteId = 'doc_note_' + Date.now();
      const div = document.createElement('div');
      div.className = 'doc-custom-line doc-custom-note doc-interactive-note onenote-sticky-note';
      div.id = noteId;
      div.contentEditable = 'false';
      div.style.cssText = 'position:relative;width:280px;min-height:95px;background:#fef08a;border:1.5px solid #eab308;border-left:5px solid #eab308;border-radius:8px;box-shadow:0 4px 14px rgba(0,0,0,0.12);margin:14px 0;display:inline-block;box-sizing:border-box;vertical-align:top;z-index:20;color:#0f172a;';
      div.innerHTML = `
        <div class="doc-note-header" style="display:flex;align-items:center;justify-content:space-between;background:rgba(0,0,0,0.06);padding:6px 10px;cursor:move;user-select:none;border-bottom:1px solid rgba(0,0,0,0.12);font-size:12px;font-weight:700;">
          <div style="display:flex;align-items:center;gap:6px;flex:1;min-width:0;">
            <i class="fas fa-note-sticky doc-note-icon" title="Change note body background color" style="cursor:pointer;color:inherit;font-size:13px;"></i>
            <span class="doc-note-title" contenteditable="true" spellcheck="false" role="textbox" aria-label="Note header name" style="outline:none;cursor:text;user-select:text;padding:1px 4px;border-radius:3px;min-width:30px;color:inherit;">Note</span>
          </div>
          <div style="display:flex;align-items:center;gap:6px;">
            <button type="button" class="doc-note-header-color-btn" title="Change note header background color" style="border:none;background:transparent;cursor:pointer;font-size:12px;color:inherit;opacity:0.8;padding:0 2px;" aria-label="Change header color"><i class="fas fa-palette"></i></button>
            <input type="color" class="doc-note-hidden-color" value="#fef08a" style="opacity:0;position:absolute;pointer-events:none;width:0;height:0;" aria-label="Note body color picker">
            <input type="color" class="doc-note-hidden-header-color" value="#fde047" style="opacity:0;position:absolute;pointer-events:none;width:0;height:0;" aria-label="Note header color picker">
            <button type="button" class="doc-note-close-btn" style="border:none;background:transparent;cursor:pointer;font-size:15px;color:inherit;opacity:0.75;padding:0 2px;line-height:1;" title="Delete Note">&times;</button>
          </div>
        </div>
        <div class="doc-note-body" contenteditable="true" style="padding:10px 12px;font-size:13px;line-height:1.6;color:inherit;outline:none;min-height:50px;box-sizing:border-box;" data-placeholder="Enter note..."></div>
      `;

      div.querySelector('.doc-note-icon')?.addEventListener('click', (e) => {
        e.stopPropagation();
        div.querySelector('.doc-note-hidden-color')?.click();
      });

      div.querySelector('.doc-note-header-color-btn')?.addEventListener('click', (e) => {
        e.stopPropagation();
        div.querySelector('.doc-note-hidden-header-color')?.click();
      });

      div.querySelector('.doc-note-hidden-color')?.addEventListener('input', (e) => {
        const curHdr = div.querySelector('.doc-note-hidden-header-color')?.value;
        applyNoteBackgroundColor(div, e.target.value, curHdr);
      });

      div.querySelector('.doc-note-hidden-header-color')?.addEventListener('input', (e) => {
        const curBody = div.querySelector('.doc-note-hidden-color')?.value || div.style.backgroundColor || '#fef08a';
        applyNoteBackgroundColor(div, curBody, e.target.value);
      });

      return div;
    }

    // Save note on input / blur
    document.addEventListener('input', (e) => {
      if (e.target.closest('.doc-note-body, .excel-note-body, .doc-note-title')) {
        window.DocFlow.Editor?.notifyChange();
        window.DocFlow.UI?.Tabs?.saveCurrent?.();
      }
      if (e.target.matches('.doc-note-hidden-color')) {
        const note = e.target.closest('.doc-interactive-note, .doc-custom-note, .onenote-sticky-note, .excel-floating-note, .doc-note-card');
        if (note) {
          const curHdr = note.querySelector('.doc-note-hidden-header-color')?.value;
          applyNoteBackgroundColor(note, e.target.value, curHdr);
        }
      }
      if (e.target.matches('.doc-note-hidden-header-color')) {
        const note = e.target.closest('.doc-interactive-note, .doc-custom-note, .onenote-sticky-note, .excel-floating-note, .doc-note-card');
        if (note) {
          const curBody = note.querySelector('.doc-note-hidden-color')?.value || note.style.backgroundColor || '#fef08a';
          applyNoteBackgroundColor(note, curBody, e.target.value);
        }
      }
    });

    document.addEventListener('blur', (e) => {
      if (e.target.closest?.('.doc-note-body, .excel-note-body, .doc-note-title')) {
        window.DocFlow.Editor?.notifyChange();
        window.DocFlow.UI?.Tabs?.saveCurrent?.();
      }
    }, true);

    // Note color change and delete handlers across all documents
    document.addEventListener('click', e => {
      const icon = e.target.closest('.doc-note-icon');
      if (icon) {
        const note = icon.closest('.doc-interactive-note, .doc-custom-note, .onenote-sticky-note, .excel-floating-note, .doc-note-card');
        const colorInput = note?.querySelector('.doc-note-hidden-color');
        if (colorInput) {
          e.stopPropagation();
          colorInput.click();
        }
        return;
      }

      const hdrBtn = e.target.closest('.doc-note-header-color-btn');
      if (hdrBtn) {
        const note = hdrBtn.closest('.doc-interactive-note, .doc-custom-note, .onenote-sticky-note, .excel-floating-note, .doc-note-card');
        const colorInput = note?.querySelector('.doc-note-hidden-header-color');
        if (colorInput) {
          e.stopPropagation();
          colorInput.click();
        }
        return;
      }

      const closeBtn = e.target.closest('.doc-note-close-btn, .excel-note-close-btn');
      if (closeBtn) {
        e.stopPropagation();
        const note = closeBtn.closest('.doc-interactive-note, .doc-custom-note, .onenote-sticky-note, .excel-floating-note, .doc-note-card');
        if (note) {
          const coord = note.getAttribute('data-target-coord');
          if (coord) {
            const activeCell = document.querySelector(`.excel-grid-table td[data-coord="${coord}"]`);
            if (activeCell) activeCell.classList.remove('excel-has-note');
          }
          note.remove();
          window.DocFlow.Editor?.notifyChange?.();
          window.DocFlow.UI?.Tabs?.saveCurrent?.();
          showToast('Note deleted', 'info');
        }
        return;
      }
    });

    // Prevent user from automatically exiting note on double enter (Issue 3.a)
    document.addEventListener('keydown', e => {
      const noteBody = e.target.closest?.('.doc-note-body, .excel-note-body');
      if (noteBody && e.key === 'Enter') {
        e.preventDefault();
        e.stopPropagation();
        const sel = window.getSelection();
        if (sel && sel.rangeCount) {
          const range = sel.getRangeAt(0);
          range.deleteContents();
          const br = document.createElement('br');
          range.insertNode(br);
          if (!br.nextSibling) {
            const trailing = document.createElement('br');
            br.parentNode.appendChild(trailing);
          }
          const newRange = document.createRange();
          newRange.setStartAfter(br);
          newRange.collapse(true);
          sel.removeAllRanges();
          sel.addRange(newRange);
          window.DocFlow.Editor?.notifyChange?.();
        }
      }
    });

    // Enter key inside note title moves focus into note body
    document.addEventListener('keydown', e => {
      const titleEl = e.target.closest?.('.doc-note-title');
      if (titleEl && e.key === 'Enter') {
        e.preventDefault();
        e.stopPropagation();
        const note = titleEl.closest('.doc-interactive-note, .doc-custom-note, .onenote-sticky-note, .excel-floating-note, .doc-note-card');
        note?.querySelector('.doc-note-body, .excel-note-body')?.focus();
      }
    });

    $('#insertStickyNoteBtn')?.addEventListener('click', () => {
      if (window.DocFlow.currentMode === 'empty') {
        showToast('Please open or create a document first', 'warning');
        return;
      }

      // PDF Document mode support (Issue 3.a)
      if (window.DocFlow.currentMode === 'pdf') {
        const curPdfPage = document.querySelector('.pdf-page-wrap.visible') ||
          document.querySelector('.pdf-page-wrap') ||
          document.getElementById('pdfPages');
        if (curPdfPage) {
          if (getComputedStyle(curPdfPage).position === 'static') {
            curPdfPage.style.position = 'relative';
          }
          const noteElem = createInteractiveNoteElement();
          noteElem.style.position = 'absolute';
          noteElem.style.left = '40px';
          noteElem.style.top = '40px';
          noteElem.style.zIndex = '50';
          curPdfPage.appendChild(noteElem);
          window.DocFlow.ImageManager?.attachLineListeners?.(noteElem);
          noteElem.querySelector('.doc-note-body')?.focus();
          showToast('Note inserted on PDF page', 'success');
          return;
        }
      }

      if (window.DocFlow.currentMode !== 'edit') return;
      const excelContainer = document.querySelector('.excel-spreadsheet-container');
      if (excelContainer) {
        window.DocFlow.Editor?.saveSnapshot?.(true);
        if (getComputedStyle(excelContainer).position === 'static') {
          excelContainer.style.position = 'relative';
        }
        const activeCell = (window._activeExcelCell && excelContainer.contains(window._activeExcelCell))
          ? window._activeExcelCell
          : (excelContainer.querySelector('td.excel-cell-selected') || excelContainer.querySelector('tbody td'));
        if (activeCell) {
          activeCell.classList.add('excel-has-note');
          const coord = activeCell.dataset.coord || 'Cell';
          const cRect = activeCell.getBoundingClientRect();
          const pRect = excelContainer.getBoundingClientRect();
          const leftPos = Math.max(10, Math.round(cRect.left - pRect.left + excelContainer.scrollLeft + cRect.width + 10));
          const topPos = Math.max(10, Math.round(cRect.top - pRect.top + excelContainer.scrollTop));

          const noteDiv = document.createElement('div');
          noteDiv.className = 'excel-floating-note doc-note-card';
          noteDiv.setAttribute('data-target-coord', coord);
          noteDiv.style.cssText = `position:absolute;left:${leftPos}px;top:${topPos}px;width:190px;min-height:95px;background:#fef9c3;border:1.5px solid #facc15;border-left:5px solid #facc15;border-radius:6px;box-shadow:0 4px 12px rgba(0,0,0,0.15);padding:8px 10px;z-index:35;font-size:12px;color:#0f172a;cursor:default;box-sizing:border-box;`;
          noteDiv.innerHTML = `
            <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:6px;font-weight:700;font-size:11px;color:inherit;border-bottom:1px solid rgba(0,0,0,0.12);padding-bottom:3px;cursor:move;user-select:none;" class="excel-note-header">
              <div style="display:flex;align-items:center;gap:4px;flex:1;min-width:0;">
                <i class="fas fa-note-sticky doc-note-icon" title="Change note body background color" style="cursor:pointer;color:inherit;font-size:12px;"></i>
                <span class="doc-note-title" contenteditable="true" spellcheck="false" role="textbox" aria-label="Note header name" style="outline:none;cursor:text;user-select:text;padding:1px 3px;border-radius:3px;min-width:24px;color:inherit;">Note</span>
              </div>
              <div style="display:flex;align-items:center;gap:4px;">
                <button type="button" class="doc-note-header-color-btn" title="Change note header background color" style="border:none;background:transparent;cursor:pointer;font-size:11px;color:inherit;opacity:0.8;padding:0 2px;" aria-label="Change header color"><i class="fas fa-palette"></i></button>
                <input type="color" class="doc-note-hidden-color" value="#fef9c3" style="opacity:0;position:absolute;pointer-events:none;width:0;height:0;" aria-label="Note body color picker">
                <input type="color" class="doc-note-hidden-header-color" value="#fde047" style="opacity:0;position:absolute;pointer-events:none;width:0;height:0;" aria-label="Note header color picker">
                <button type="button" class="excel-note-close-btn doc-note-close-btn" style="border:none;background:transparent;cursor:pointer;color:inherit;font-size:14px;padding:0 2px;line-height:1;opacity:0.8;" title="Delete Note">&times;</button>
              </div>
            </div>
            <div class="excel-note-body doc-note-body" contenteditable="true" style="outline:none;min-height:50px;word-break:break-word;color:inherit;" data-placeholder="Enter note..."></div>
          `;

          noteDiv.querySelector('.doc-note-icon')?.addEventListener('click', (e) => {
            e.stopPropagation();
            noteDiv.querySelector('.doc-note-hidden-color')?.click();
          });
          noteDiv.querySelector('.doc-note-header-color-btn')?.addEventListener('click', (e) => {
            e.stopPropagation();
            noteDiv.querySelector('.doc-note-hidden-header-color')?.click();
          });
          noteDiv.querySelector('.doc-note-hidden-color')?.addEventListener('input', (e) => {
            const curHdr = noteDiv.querySelector('.doc-note-hidden-header-color')?.value;
            applyNoteBackgroundColor(noteDiv, e.target.value, curHdr);
          });
          noteDiv.querySelector('.doc-note-hidden-header-color')?.addEventListener('input', (e) => {
            const curBody = noteDiv.querySelector('.doc-note-hidden-color')?.value || noteDiv.style.backgroundColor || '#fef9c3';
            applyNoteBackgroundColor(noteDiv, curBody, e.target.value);
          });

          // Header dragging
          const hdr = noteDiv.querySelector('.excel-note-header');
          let isDragging = false, dragX = 0, dragY = 0, initLeft = 0, initTop = 0;
          hdr.addEventListener('mousedown', (e) => {
            if (e.target.closest('.excel-note-close-btn, .doc-note-close-btn, .doc-note-title, .doc-note-icon, .doc-note-header-color-btn, input, button')) return;
            e.preventDefault();
            isDragging = true;
            dragX = e.clientX;
            dragY = e.clientY;
            initLeft = parseInt(noteDiv.style.left, 10) || leftPos;
            initTop = parseInt(noteDiv.style.top, 10) || topPos;
            const onMouseMove = (me) => {
              if (!isDragging) return;
              noteDiv._hasBeenDragged = true;
              noteDiv.style.left = (initLeft + (me.clientX - dragX)) + 'px';
              noteDiv.style.top = (initTop + (me.clientY - dragY)) + 'px';
            };
            const onMouseUp = () => {
              isDragging = false;
              document.removeEventListener('mousemove', onMouseMove);
              document.removeEventListener('mouseup', onMouseUp);
              window.DocFlow.Editor?.notifyChange();
            };
            document.addEventListener('mousemove', onMouseMove);
            document.addEventListener('mouseup', onMouseUp);
          });

          // Close button
          noteDiv.querySelector('.excel-note-close-btn').addEventListener('click', (e) => {
            e.stopPropagation();
            noteDiv.remove();
            activeCell.classList.remove('excel-has-note');
            window.DocFlow.Editor?.notifyChange();
            window.DocFlow.Editor?.saveSnapshot?.(true);
            showToast('Cell note removed', 'info');
          });

          // Hide other cell notes so only active cell's note is shown
          excelContainer.querySelectorAll('.excel-floating-note').forEach(n => {
            if (n.getAttribute('data-target-coord') !== coord) {
              n.style.display = 'none';
            }
          });
          noteDiv.style.display = 'block';

          excelContainer.appendChild(noteDiv);
          const body = noteDiv.querySelector('.excel-note-body');
          body.addEventListener('input', () => {
            window.DocFlow.Editor?.notifyChange();
            window.DocFlow.UI?.Tabs?.saveCurrent?.();
          });
          body.addEventListener('blur', () => {
            window.DocFlow.Editor?.notifyChange();
            window.DocFlow.UI?.Tabs?.saveCurrent?.();
          });
          body.focus();
          window.DocFlow.Editor?.notifyChange();
          window.DocFlow.Editor?.saveSnapshot?.(true);
          showToast(`Note inserted for cell ${coord}`, 'success');
          return;
        }
      }

      // Non-Excel Documents (Word, PPT, TXT, HTML, MD)
      window.DocFlow.Editor?.saveSnapshot?.(true);
      const noteElem = createInteractiveNoteElement();

      // If PowerPoint presentation mode, insert onto active slide
      const activeSlide = window.DocFlow?.getCurrentSlideWrapper?.() || document.querySelector('#editor .pptx-slide-wrapper.active-slide') || document.querySelector('#editor .pptx-slide-card.active-slide') || document.querySelector('#editor .pptx-slide-wrapper') || document.querySelector('#editor .pptx-slide-card');
      if (activeSlide && (document.body.classList.contains('slide-deck-mode') || window.DocFlow?.isPptxDocument?.())) {
        const slideCard = activeSlide.classList.contains('pptx-slide-card') ? activeSlide : (activeSlide.querySelector('.pptx-slide-card') || activeSlide.querySelector('.pptx-slide-content') || activeSlide);
        noteElem.style.zIndex = '30';
        placePptSlideElement(slideCard, noteElem, { defaultW: 220, defaultH: 120 });
        window.DocFlow.ImageManager?.attachLineListeners?.(noteElem);
        noteElem.querySelector('.doc-note-body')?.focus();
        window.DocFlow.Editor?.notifyChange();
        window.DocFlow.Editor?.saveSnapshot?.(true);
        window.DocFlow.UI?.Tabs?.saveCurrent?.();
        showToast('Inserted Note on slide', 'success');
        return;
      }

      // Word / TXT / HTML / MD flow document
      const editorEl = document.body.classList.contains('docx-mode')
        ? (window.DocEditor?.getActiveFlow?.() || document.getElementById('workspace'))
        : document.getElementById('editor');
      if (editorEl) {
        window.DocFlow.Editor?.insertHtmlAtCursor(noteElem.outerHTML + '<p><br></p>');
        window.DocFlow.Editor?.notifyChange();
        window.DocFlow.Editor?.saveSnapshot?.(true);
        if (document.body.classList.contains('docx-mode')) window.DocEditor?.repaginate?.();
        window.DocFlow.UI?.Tabs?.saveCurrent?.();
        setTimeout(() => {
          const inserted = document.getElementById(noteElem.id);
          if (inserted) {
            window.DocFlow.ImageManager?.attachLineListeners?.(inserted);
            inserted.querySelector('.doc-note-body')?.focus();
          }
        }, 50);
        showToast('Inserted Note', 'success');
      }
    });

    const insertPageBreakAction = () => {
      if (window.DocFlow.currentMode !== 'edit') return;
      const excelContainer = document.querySelector('.excel-spreadsheet-container');
      if (excelContainer) {
        const table = excelContainer.querySelector('.excel-grid-table');
        if (table) {
          const targetRow = (window._activeExcelCell && window._activeExcelCell.closest('tr')) || table.querySelector('tbody tr');
          if (targetRow) {
            window.DocFlow.Editor?.saveSnapshot?.(true);
            targetRow.classList.add('excel-page-break-bottom');
            const colCount = targetRow.children.length || 10;
            const next = targetRow.nextElementSibling;
            if (!next || !next.classList.contains('excel-page-break-row')) {
              const pbRow = document.createElement('tr');
              pbRow.className = 'excel-page-break-row';
              pbRow.contentEditable = 'false';
              pbRow.innerHTML = `<td colspan="${colCount}" class="excel-page-break-cell"><div class="excel-page-break-divider"><i class="fas fa-file-invoice"></i> --- Page Break (Page splits here on print/export) ---</div></td>`;
              targetRow.parentNode.insertBefore(pbRow, targetRow.nextSibling);
            }
            window.DocFlow.Editor?.notifyChange?.();
            showToast(`Page break inserted below row ${targetRow.rowIndex || 1}`, 'success');
            return;
          }
        }
      }
      window.DocFlow.Editor?.insertHtmlAtCursor(
        '<div class="doc-page-break" contenteditable="false"><div class="doc-page-break-line"><span>Page Break</span></div></div><p><br></p>'
      );
      if (document.body.classList.contains('docx-mode')) window.DocEditor?.repaginate?.(true);
      window.DocFlow.Editor?.notifyChange();
      showToast('Page break inserted', 'info');
    };
    $('#layoutPageBreakBtn')?.addEventListener('click', insertPageBreakAction);
    $('#ribbonInsertPageBreakBtn')?.addEventListener('click', insertPageBreakAction);

    // 4. Layout Panel (Margins, Paper Size, Multi-Columns, Watermark)
    // Margins Popover
    const marginBtn = $('#marginDropdownBtn');
    const marginPopover = $('#marginPopover');
    if (marginBtn && marginPopover) {
      marginBtn.addEventListener('click', e => {
        e.stopPropagation();
        if (!requireLayoutFeatureAllowed('margins')) return;
        const wasOpen = marginPopover.classList.contains('show');
        if (window.DocFlow?.UI?.closeAllPopovers) window.DocFlow.UI.closeAllPopovers();
        if (!wasOpen) {
          if (window.DocFlow?.UI?.positionPopover) {
            window.DocFlow.UI.positionPopover(marginBtn, marginPopover);
          } else {
            marginPopover.classList.add('show');
          }
        }
      });

      $$('.margin-opt-item[data-margin]').forEach(item => {
        item.addEventListener('click', () => {
          const type = item.dataset.margin;
          if (type === 'custom') {
            marginPopover.classList.remove('show');
            openModal('#customMarginModal');
            return;
          }
          applyMarginPreset(type);
          $$('.margin-opt-item[data-margin]').forEach(el => el.classList.remove('active'));
          item.classList.add('active');
          marginPopover.classList.remove('show');
        });
      });
    }

    // Custom Margins Dialog (Bug 5)
    $('#marginCustomItem')?.addEventListener('click', () => {
      marginPopover?.classList.remove('show');
      openModal('#customMarginModal');
    });

    $('#customMarginCancel')?.addEventListener('click', () => closeModal('#customMarginModal'));
    $('#customMarginApply')?.addEventListener('click', () => {
      if (!requireLayoutFeatureAllowed('margins')) {
        closeModal('#customMarginModal');
        return;
      }
      const top = parseInt($('#customMarginTop')?.value, 10) || 72;
      const bottom = parseInt($('#customMarginBottom')?.value, 10) || 72;
      const left = parseInt($('#customMarginLeft')?.value, 10) || 72;
      const right = parseInt($('#customMarginRight')?.value, 10) || 72;
      const page = $('.editor-page');
      if (page) {
        const padStr = `${top}px ${right}px ${bottom}px ${left}px`;
        page.style.padding = padStr;
        page.style.setProperty('--editor-page-padding', padStr);
        document.documentElement.style.setProperty('--editor-page-padding', padStr);
      }
      if (document.body.classList.contains('docx-mode') && window.DocEditor?.setMarginsPx) {
        window.DocEditor.setMarginsPx({ top, bottom, left, right });
      }
      updateLayoutSetting('margin', { top, bottom, left, right });
      showToast(`Custom margins applied: ${top}px, ${right}px, ${bottom}px, ${left}px`, 'success');
      window.DocFlow?.Editor?.notifyChange?.();
      closeModal('#customMarginModal');
    });

    function applyMarginPreset(type, save = true) {
      if (!requireLayoutFeatureAllowed('margins')) return;
      const page = $('.editor-page');
      if (!page && !document.body.classList.contains('docx-mode')) return;
      const isMobile = window.innerWidth <= 768;
      let padStr = '72px 72px';
      let docxPx = null;
      switch (type) {
        case 'normal':
          padStr = isMobile ? '24px 16px' : '72px 72px';
          docxPx = null;
          showToast('Margins: Normal (1 inch)', 'info');
          break;
        case 'narrow':
          padStr = isMobile ? '16px 10px' : '36px 36px';
          docxPx = isMobile ? { top: 48, bottom: 42, left: 10, right: 10 } : { top: 36, bottom: 36, left: 36, right: 36 };
          showToast('Margins: Narrow (0.5 inch)', 'info');
          break;
        case 'moderate':
          padStr = isMobile ? '24px 20px' : '72px 54px';
          docxPx = isMobile ? { top: 52, bottom: 46, left: 20, right: 20 } : { top: 72, bottom: 72, left: 54, right: 54 };
          showToast('Margins: Moderate (1" Top/Bottom, 0.75" Left/Right)', 'info');
          break;
        case 'wide':
          padStr = isMobile ? '28px 24px' : '72px 108px';
          docxPx = isMobile ? { top: 56, bottom: 50, left: 24, right: 24 } : { top: 72, bottom: 72, left: 108, right: 108 };
          showToast('Margins: Wide (1.5 inch)', 'info');
          break;
        case 'mirrored':
          padStr = isMobile ? '24px 20px 24px 16px' : '72px 90px 72px 72px';
          docxPx = isMobile ? { top: 52, bottom: 46, left: 16, right: 20 } : { top: 72, bottom: 72, left: 72, right: 90 };
          showToast('Margins: Mirrored', 'info');
          break;
        case 'office2003':
          padStr = isMobile ? '24px 20px' : '72px 90px';
          docxPx = isMobile ? { top: 52, bottom: 46, left: 20, right: 20 } : { top: 72, bottom: 72, left: 90, right: 90 };
          showToast('Margins: Office 2003 Default', 'info');
          break;
        case 'zero':
          padStr = isMobile ? '8px 8px' : '16px 20px';
          docxPx = isMobile ? { top: 48, bottom: 42, left: 8, right: 8 } : { top: 48, bottom: 42, left: 20, right: 20 };
          showToast('Margins: Zero / Full Width', 'info');
          break;
      }
      if (page) {
        page.style.padding = padStr;
        page.style.setProperty('--editor-page-padding', padStr);
      }
      document.documentElement.style.setProperty('--editor-page-padding', padStr);
      if (document.body.classList.contains('docx-mode') && window.DocEditor?.setMarginsPx) {
        window.DocEditor.setMarginsPx(docxPx);
      }
      if (save) updateLayoutSetting('margin', type);
      window.DocFlow?.Editor?.notifyChange?.();
    }

    // Page Size Popover
    const pageSizeBtn = $('#pageSizeDropdownBtn');
    const pageSizePopover = $('#pageSizePopover');
    if (pageSizeBtn && pageSizePopover) {
      pageSizeBtn.addEventListener('click', e => {
        e.stopPropagation();
        if (!requireLayoutFeatureAllowed('size')) return;
        const wasOpen = pageSizePopover.classList.contains('show');
        if (window.DocFlow?.UI?.closeAllPopovers) window.DocFlow.UI.closeAllPopovers();
        if (!wasOpen) {
          if (window.DocFlow?.UI?.positionPopover) {
            window.DocFlow.UI.positionPopover(pageSizeBtn, pageSizePopover);
          } else {
            pageSizePopover.classList.add('show');
          }
        }
      });

      $$('.margin-opt-item[data-size]').forEach(item => {
        item.addEventListener('click', () => {
          const size = item.dataset.size;
          applyPageSize(size);
          $$('.margin-opt-item[data-size]').forEach(el => el.classList.remove('active'));
          item.classList.add('active');
          pageSizePopover.classList.remove('show');
        });
      });
    }

    function applyPageSize(size, save = true) {
      if (!requireLayoutFeatureAllowed('size')) return;
      if (applyDocxPaperSize(size) && size === 'full') {
        showToast('Paper Size: Full Page (Edge-to-edge)', 'info');
        if (save) updateLayoutSetting('size', 'full');
        return;
      }

      const page = $('.editor-page');
      if (!page) return;
      const wrap = $('#editorWrap');
      const excelContainer = document.querySelector('.excel-spreadsheet-container');
      const isExcel = !!excelContainer || wrap?.classList.contains('is-excel-mode');

      if (size === 'full') {
        if (wrap) {
          wrap.classList.add('full-size-active');
          wrap.style.backgroundColor = '#ffffff';
        }
        page.style.maxWidth = '100%';
        page.style.width = '100%';
        page.style.minHeight = '100%';
        page.style.height = 'auto'; // Fix for Issue 1b: allows full expansion, no dull/grey lower half
        page.style.backgroundColor = '#ffffff';
        page.style.margin = '0';
        page.style.padding = isExcel ? '0' : '40px 60px';
        if (excelContainer) {
          excelContainer.style.maxWidth = '100%';
          excelContainer.style.width = '100%';
          excelContainer.style.height = '100%';
          excelContainer.style.minHeight = '100%';
          excelContainer.style.margin = '0';
          excelContainer.style.borderRadius = '0';
          excelContainer.style.boxShadow = 'none';
        }
        showToast('Paper Size: Full Page (Full width & height edge-to-edge)', 'info');
        if (save) updateLayoutSetting('size', 'full');
        return;
      }

      if (wrap) {
        wrap.classList.remove('full-size-active');
        wrap.style.backgroundColor = '';
      }
      page.style.width = '';
      page.style.height = '';
      page.style.padding = '';

      switch (size) {
        case 'letter':
          if (isExcel) {
            page.style.maxWidth = '1056px';
            page.style.minHeight = '816px';
          } else {
            page.style.maxWidth = '816px';
            page.style.minHeight = '1056px';
          }
          showToast('Paper Size: Letter (8.5" × 11")', 'info');
          break;
        case 'a4':
          if (isExcel) {
            page.style.maxWidth = '1123px';
            page.style.minHeight = '794px';
          } else {
            page.style.maxWidth = '794px';
            page.style.minHeight = '1123px';
          }
          showToast('Paper Size: A4 (210 × 297 mm)', 'info');
          break;
        case 'legal':
          if (isExcel) {
            page.style.maxWidth = '1344px';
            page.style.minHeight = '816px';
          } else {
            page.style.maxWidth = '816px';
            page.style.minHeight = '1344px';
          }
          showToast('Paper Size: Legal (8.5" × 14")', 'info');
          break;
        case 'custom':
          openModal('#customPageSizeModal');
          break;
        case 'executive':
          page.style.maxWidth = isExcel ? '1008px' : '696px';
          page.style.minHeight = isExcel ? '696px' : '1008px';
          showToast('Paper Size: Executive (7.25" × 10.5")', 'info');
          break;
        case 'a3':
          page.style.maxWidth = '1587px';
          page.style.minHeight = '1123px';
          showToast('Paper Size: A3 (297 × 420 mm)', 'info');
          break;
        case 'a5':
          page.style.maxWidth = isExcel ? '794px' : '560px';
          page.style.minHeight = isExcel ? '560px' : '794px';
          showToast('Paper Size: A5 (148 × 210 mm)', 'info');
          break;
        case 'b4':
          page.style.maxWidth = isExcel ? '1334px' : '945px';
          page.style.minHeight = isExcel ? '945px' : '1334px';
          showToast('Paper Size: B4 (250 × 353 mm)', 'info');
          break;
        case 'b5':
          page.style.maxWidth = isExcel ? '971px' : '688px';
          page.style.minHeight = isExcel ? '688px' : '971px';
          showToast('Paper Size: B5 (182 × 257 mm)', 'info');
          break;
        case 'tabloid':
          page.style.maxWidth = isExcel ? '1632px' : '1056px';
          page.style.minHeight = isExcel ? '1056px' : '1632px';
          showToast('Paper Size: Tabloid (11" × 17")', 'info');
          break;
        case 'statement':
          page.style.maxWidth = isExcel ? '816px' : '528px';
          page.style.minHeight = isExcel ? '528px' : '816px';
          showToast('Paper Size: Statement (5.5" × 8.5")', 'info');
          break;
        case 'envelope':
          page.style.maxWidth = '416px';
          page.style.minHeight = '832px';
          showToast('Paper Size: Envelope DL', 'info');
          break;
      }

      if (save && size !== 'custom') updateLayoutSetting('size', size);

      // Excel container paper sizing (Problem 1.10)
      if (excelContainer) {
        excelContainer.style.maxWidth = page.style.maxWidth;
        excelContainer.style.width = '100%';
        excelContainer.style.margin = '20px auto';
        excelContainer.style.boxShadow = '0 4px 16px rgba(0, 0, 0, 0.12)';
        excelContainer.style.borderRadius = '8px';
      }
    }

    // Custom Page Size Dialog
    $('#pageSizeCustomItem')?.addEventListener('click', () => {
      pageSizePopover?.classList.remove('show');
      openModal('#customPageSizeModal');
    });

    $('#customPageSizeCancel')?.addEventListener('click', () => closeModal('#customPageSizeModal'));
    $('#customPageSizeApply')?.addEventListener('click', () => {
      if (!requireLayoutFeatureAllowed('size')) {
        closeModal('#customPageSizeModal');
        return;
      }
      const w = parseInt($('#customPageWidth')?.value, 10) || 816;
      const h = parseInt($('#customPageHeight')?.value, 10) || 1056;
      if (applyDocxPaperSize({ width: w, height: h })) {
        updateLayoutSetting('size', { width: w, height: h });
        showToast(`Custom Page Size applied: ${Math.round(w * 25.4 / 96 * 10) / 10} × ${Math.round(h * 25.4 / 96 * 10) / 10} mm`, 'success');
        closeModal('#customPageSizeModal');
        return;
      }
      const page = $('.editor-page');
      if (page) {
        page.style.maxWidth = `${w}px`;
        page.style.width = `${w}px`;
        page.style.minHeight = `${h}px`;
        const excelContainer = document.querySelector('.excel-spreadsheet-container');
        if (excelContainer) {
          excelContainer.style.maxWidth = `${w}px`;
          excelContainer.style.width = `${w}px`;
          excelContainer.style.margin = '20px auto';
        }
        updateLayoutSetting('size', { width: w, height: h });
        showToast(`Custom Page Size applied: ${w}px × ${h}px`, 'success');
      }
      closeModal('#customPageSizeModal');
    });

    // Columns Popover
    const columnsBtn = $('#columnsDropdownBtn');
    const columnsPopover = $('#columnsPopover');
    if (columnsBtn && columnsPopover) {
      columnsBtn.addEventListener('click', e => {
        e.stopPropagation();
        if (!requireLayoutFeatureAllowed('columns')) return;
        const wasOpen = columnsPopover.classList.contains('show');
        if (window.DocFlow?.UI?.closeAllPopovers) window.DocFlow.UI.closeAllPopovers();
        if (!wasOpen) {
          if (window.DocFlow?.UI?.positionPopover) {
            window.DocFlow.UI.positionPopover(columnsBtn, columnsPopover);
          } else {
            columnsPopover.classList.add('show');
          }
        }
      });

      $$('.margin-opt-item[data-columns]').forEach(item => {
        item.addEventListener('click', () => {
          const val = item.dataset.columns;
          if (val === 'discrete-2') {
            const discreteHtml = `
              <div class="doc-column-grid" contenteditable="false">
                <div class="doc-col-pane" contenteditable="true"><p>Column 1 content...</p></div>
                <div class="doc-col-divider"></div>
                <div class="doc-col-pane" contenteditable="true"><p>Column 2 content...</p></div>
              </div><p><br></p>`;
            window.DocFlow.Editor?.insertHtmlAtCursor(discreteHtml);
            window.DocFlow.Editor?.notifyChange();
            showToast('Inserted 2-column panes (click each column to write independently)', 'success');
          } else {
            const cols = parseInt(val, 10) || 1;
            applyColumns(cols);
          }
          $$('.margin-opt-item[data-columns]').forEach(el => el.classList.remove('active'));
          item.classList.add('active');
          columnsPopover.classList.remove('show');
        });
      });

      // Insert Column Break nested inside Columns popover (Issue 5)
      $('#popoverColumnBreakItem')?.addEventListener('click', () => {
        columnsPopover.classList.remove('show');
        if (!requireLayoutFeatureAllowed('columns')) return;
        window.DocFlow.Editor?.insertColumnBreak();
      });
    }

    function applyColumns(cols) {
      if (!requireLayoutFeatureAllowed('columns')) return;
      if (document.body.classList.contains('docx-mode') && window.DocEditor?.setColumns) {
        window.DocEditor.setColumns(cols, cols > 1);
        showToast(`Layout: ${cols} Column${cols > 1 ? 's' : ''}`, 'info');
        return;
      }
      const page = $('.editor-page');
      if (!page) return;
      page.dataset.columns = cols;
      page.style.columnCount = cols;
      page.style.columnGap = cols > 1 ? '36px' : 'normal';
      page.style.columnRule = cols > 1 ? '1px solid var(--border)' : 'none'; // Dividing line between columns
      page.style.columnFill = 'auto';
      showToast(`Layout: ${cols} Column${cols > 1 ? 's' : ''}`, 'info');
    }

    // Page Orientation, Borders, and Print Area (Issue 5)
    $('#layoutOrientationBtn')?.addEventListener('click', togglePageOrientation);
    $('#layoutPageBordersBtn')?.addEventListener('click', togglePageBorders);
    $('#layoutPrintAreaBtn')?.addEventListener('click', setPrintArea);

    // Watermark Popover
    const watermarkBtn = $('#watermarkDropdownBtn');
    const watermarkPopover = $('#watermarkPopover');
    if (watermarkBtn && watermarkPopover) {
      watermarkBtn.addEventListener('click', e => {
        e.stopPropagation();
        const wasOpen = watermarkPopover.classList.contains('show');
        if (window.DocFlow?.UI?.closeAllPopovers) window.DocFlow.UI.closeAllPopovers();
        if (!wasOpen) {
          if (window.DocFlow?.UI?.positionPopover) {
            window.DocFlow.UI.positionPopover(watermarkBtn, watermarkPopover);
          } else {
            watermarkPopover.classList.add('show');
          }
        }
      });

      $$('.margin-opt-item[data-watermark]').forEach(item => {
        item.addEventListener('click', () => {
          const wm = item.dataset.watermark;
          if (wm === 'custom') {
            watermarkPopover.classList.remove('show');
            openModal('#customWatermarkModal');
            return;
          }
          applyWatermark(wm);
          $$('.margin-opt-item[data-watermark]').forEach(el => el.classList.remove('active'));
          item.classList.add('active');
          watermarkPopover.classList.remove('show');
        });
      });
    }

    // Custom Watermark Options (Angle, Opacity, Position, Count)
    $('#watermarkCustomOption')?.addEventListener('click', () => {
      watermarkPopover?.classList.remove('show');
      openModal('#customWatermarkModal');
    });

    $('#customWatermarkAngle')?.addEventListener('input', e => {
      const l = $('#watermarkAngleVal');
      if (l) l.textContent = `${e.target.value}°`;
    });
    $('#customWatermarkOpacity')?.addEventListener('input', e => {
      const l = $('#watermarkOpacityVal');
      if (l) l.textContent = `${e.target.value}%`;
    });

    $('#customWatermarkColorPicker')?.addEventListener('input', e => {
      const select = $('#customWatermarkColor');
      if (select) {
        let matched = false;
        Array.from(select.options).forEach(opt => {
          if (opt.value.toLowerCase() === e.target.value.toLowerCase()) {
            select.value = opt.value;
            matched = true;
          }
        });
        if (!matched) select.value = 'custom';
      }
    });

    $('#customWatermarkColor')?.addEventListener('change', e => {
      const picker = $('#customWatermarkColorPicker');
      if (picker && e.target.value.startsWith('#')) {
        picker.value = e.target.value;
      }
    });

    $('#customWatermarkCancel')?.addEventListener('click', () => closeModal('#customWatermarkModal'));
    $('#customWatermarkApply')?.addEventListener('click', () => {
      const text = $('#customWatermarkText')?.value.trim() || 'CONFIDENTIAL';
      const angle = parseInt($('#customWatermarkAngle')?.value, 10) || -35;
      const opacityVal = (parseInt($('#customWatermarkOpacity')?.value, 10) || 18) / 100;
      const pos = $('#customWatermarkPosition')?.value || 'center';
      const count = $('#customWatermarkCount')?.value || '1';

      const pickerVal = $('#customWatermarkColorPicker')?.value || '#94a3b8';
      const selectVal = $('#customWatermarkColor')?.value || '#94a3b8';
      const finalHex = (selectVal === 'custom') ? pickerVal : (selectVal.startsWith('#') ? selectVal : pickerVal);

      let r = 148, g = 163, b = 184;
      if (finalHex.startsWith('#') && finalHex.length === 7) {
        r = parseInt(finalHex.slice(1, 3), 16) || 148;
        g = parseInt(finalHex.slice(3, 5), 16) || 163;
        b = parseInt(finalHex.slice(5, 7), 16) || 184;
      }
      const rgbaColor = `rgba(${r}, ${g}, ${b}, ${opacityVal})`;

      applyWatermark(text, angle, rgbaColor, pos, count);
      closeModal('#customWatermarkModal');
    });

    function applyWatermark(text, angle = -35, color = 'rgba(148, 163, 184, 0.18)', pos = 'center', count = '1') {
      if (document.body.classList.contains('docx-mode') && window.DocEditor?.setWatermark) {
        if (!text || text === 'none') {
          window.DocEditor.setWatermark('none');
          window.DocFlow.activeWatermark = null;
          showToast('Watermark removed', 'info');
          return;
        }
        window.DocFlow.activeWatermark = { text, angle, color, pos, count };
        window.DocEditor.setWatermark(text, { buildHtml: () => buildWatermarkHtml(window.DocFlow.activeWatermark), pos });
        showToast(`Watermark applied (${text})`, 'info');
        return;
      }
      const page = $('.editor-page');
      if (!page) return;
      let existingWm = page.querySelector('.doc-watermark-overlay');
      if (!existingWm) {
        existingWm = document.createElement('div');
        existingWm.className = 'doc-watermark-overlay';
        existingWm.contentEditable = 'false';
        existingWm.setAttribute('contenteditable', 'false');
        existingWm.setAttribute('aria-hidden', 'true');
        page.style.position = 'relative';
        page.prepend(existingWm);
      }

      if (!text || text === 'none') {
        existingWm.remove();
        window.DocFlow.activeWatermark = null;
        showToast('Watermark removed', 'info');
        return;
      }

      window.DocFlow.activeWatermark = { text, angle, color, pos, count };

      let alignStyle = 'align-items: center; justify-content: center;';
      if (pos === 'top') alignStyle = 'align-items: flex-start; justify-content: center; padding-top: 80px;';
      if (pos === 'bottom') alignStyle = 'align-items: flex-end; justify-content: center; padding-bottom: 80px;';

      existingWm.contentEditable = 'false';
      existingWm.setAttribute('contenteditable', 'false');
      existingWm.setAttribute('aria-hidden', 'true');
      existingWm.style.cssText = `position: absolute; inset: 0; display: flex; ${alignStyle} pointer-events: none !important; z-index: 0; user-select: none !important; -webkit-user-select: none !important; overflow: hidden;`;
      existingWm.innerHTML = buildWatermarkHtml(window.DocFlow.activeWatermark);
      showToast(`Watermark applied (${text})`, 'info');
    }

    // Layout Office Setup Buttons (Sheet Layout & Slide 16:9)
    $('#layoutExcelFitBtn')?.addEventListener('click', () => {
      const page = $('.editor-page');
      if (!page) return;
      const isWide = page.classList.toggle('wide-sheet-mode');
      $('#layoutExcelFitBtn')?.classList.toggle('active', isWide);
      showToast(isWide ? 'Excel Sheet Layout: 1200px Wide Mode ON' : 'Excel Sheet Layout: OFF (Normal Width)', 'info');
    });
    $('#layoutPptAspectBtn')?.addEventListener('click', () => {
      const page = $('.editor-page');
      if (!page) return;
      const isAspect = page.classList.toggle('slide-aspect-mode');
      $('#layoutPptAspectBtn')?.classList.toggle('active', isAspect);
      showToast(isAspect ? 'PowerPoint 16:9 Aspect Ratio ON' : 'PowerPoint 16:9 Aspect Ratio OFF', 'info');
    });

    // Dismiss Layout, View, PPT, Excel & Bullet Popovers on outside click
    document.addEventListener('click', e => {
      if (!e.target.closest('#marginDropdownWrap') &&
        !e.target.closest('#pageSizeDropdownWrap') &&
        !e.target.closest('#columnsDropdownWrap') &&
        !e.target.closest('#watermarkDropdownWrap') &&
        !e.target.closest('#hyphenDropdownWrap') &&
        !e.target.closest('#pageBorderDropdownWrap') &&
        !e.target.closest('#pptNewSlideDropdownWrap') &&
        !e.target.closest('#pptLayoutDropdownWrap') &&
        !e.target.closest('#pptSlideSizeDropdownWrap') &&
        !e.target.closest('#pptBgImageDropdownWrap') &&
        !e.target.closest('#pptTransitionDropdownWrap') &&
        !e.target.closest('#pptAnimationDropdownWrap') &&
        !e.target.closest('#excelFormulaDropdownWrap') &&
        !e.target.closest('#excelBorderDropdownWrap') &&
        !e.target.closest('#pptSlideDropdownWrap') &&
        !e.target.closest('#paraSpacingDropdownWrap') &&
        !e.target.closest('#pagePaddingDropdownWrap') &&
        !e.target.closest('#zoomPresetsDropdownWrap') &&
        !e.target.closest('.pptx-sidebar-add-wrap') &&
        !e.target.closest('.bullet-dropdown-wrap')) {
        $('#marginPopover')?.classList.remove('show');
        $('#pageSizePopover')?.classList.remove('show');
        $('#columnsPopover')?.classList.remove('show');
        $('#watermarkPopover')?.classList.remove('show');
        $('#hyphenPopover')?.classList.remove('show');
        $('#pageBorderPopover')?.classList.remove('show');
        $('#paraSpacingPopover')?.classList.remove('show');
        $('#pagePaddingPopover')?.classList.remove('show');
        $('#zoomPresetsPopover')?.classList.remove('show');
        $('#pptNewSlidePopover')?.classList.remove('show');
        $('#pptLayoutPopover')?.classList.remove('show');
        $('#pptSlideSizePopover')?.classList.remove('show');
        $('#pptBgImagePopover')?.classList.remove('show');
        $('#pptTransitionPopover')?.classList.remove('show');
        $('#pptAnimationPopover')?.classList.remove('show');
        $('#excelFormulaPopover')?.classList.remove('show');
        $('#excelBorderPopover')?.classList.remove('show');
        $('#pptSlidePopover')?.classList.remove('show');
        $('#pptxSidebarAddPopover')?.classList.remove('show');
      }
    });

    // 5. Layout Ribbon Panel Controls

    $('#layoutParaSpacingBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      const pop = $('#paraSpacingPopover');
      const btn = $('#layoutParaSpacingBtn');
      if (pop?.classList.contains('show')) pop.classList.remove('show');
      else if (pop && btn) window.DocFlow.UI.positionPopover(btn, pop);
    });
    $$('#paraSpacingPopover .margin-opt-item').forEach(item => {
      item.addEventListener('click', () => {
        const spacing = item.dataset.spacing;
        const editor = $('#editor');
        if (editor) {
          editor.classList.remove('para-spacing-tight', 'para-spacing-relaxed', 'para-spacing-double');
          if (spacing !== 'normal') editor.classList.add(`para-spacing-${spacing}`);
          if (document.body.classList.contains('docx-mode') && window.DocEditor?.setParaSpacing) {
            window.DocEditor.setParaSpacing(spacing);
          }
          $$('#paraSpacingPopover .margin-opt-item').forEach(el => el.classList.remove('active'));
          item.classList.add('active');
          showToast(`Paragraph spacing: ${spacing}`, 'info');
          updateLayoutSetting('spacing', spacing);
          window.DocFlow.Editor?.notifyChange();
        }
        $('#paraSpacingPopover')?.classList.remove('show');
      });
    });

    $('#layoutPagePaddingBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      const pop = $('#pagePaddingPopover');
      const btn = $('#layoutPagePaddingBtn');
      if (pop?.classList.contains('show')) pop.classList.remove('show');
      else if (pop && btn) window.DocFlow.UI.positionPopover(btn, pop);
    });
    $$('#pagePaddingPopover .margin-opt-item').forEach(item => {
      item.addEventListener('click', () => {
        const pad = item.dataset.padding;
        const page = $('.editor-page');
        if (page) {
          const padMapDesktop = { compact: '36px 36px', normal: '72px 72px', spacious: '96px 96px', edge: '12px 16px' };
          const padStr = padMapDesktop[pad] || '72px 72px';
          page.style.padding = padStr;
          page.style.setProperty('--editor-page-padding', padStr);
          document.documentElement.style.setProperty('--editor-page-padding', padStr);
          if (document.body.classList.contains('docx-mode') && window.DocEditor?.setMarginsPx) {
            const pxMap = { compact: { top: 36, bottom: 36, left: 36, right: 36 }, normal: null, spacious: { top: 96, bottom: 96, left: 96, right: 96 }, edge: { top: 12, bottom: 12, left: 16, right: 16 } };
            window.DocEditor.setMarginsPx(pxMap[pad] !== undefined ? pxMap[pad] : null);
          }
          $$('#pagePaddingPopover .margin-opt-item').forEach(el => el.classList.remove('active'));
          item.classList.add('active');
          showToast(`Page padding: ${pad}`, 'info');
          updateLayoutSetting('padding', pad);
          window.DocFlow.Editor?.notifyChange();
        }
        $('#pagePaddingPopover')?.classList.remove('show');
      });
    });

    $('#layoutHyphenBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      const pop = $('#hyphenPopover');
      const btn = $('#layoutHyphenBtn');
      if (pop?.classList.contains('show')) {
        pop.classList.remove('show');
      } else if (pop && btn) {
        window.DocFlow.UI.positionPopover(btn, pop);
      }
    });
    $$('#hyphenPopover .margin-opt-item').forEach(item => {
      item.addEventListener('click', () => {
        const hyp = item.dataset.hyphen;
        const page = $('.editor-page');
        if (page) {
          const isAuto = hyp === 'auto';
          page.classList.toggle('doc-hyphen-auto', isAuto);
          if (document.body.classList.contains('docx-mode') && window.DocEditor?.setHyphenation) {
            window.DocEditor.setHyphenation(isAuto);
          }
          $$('#hyphenPopover .margin-opt-item').forEach(el => el.classList.remove('active'));
          item.classList.add('active');
          showToast(`Hyphenation: ${isAuto ? 'Automatic' : 'None'}`, 'info');
        }
        $('#hyphenPopover')?.classList.remove('show');
      });
    });

    // Layout Ribbon Controls (Header & Footer Modal & Handlers - Item 3)
    function openHeaderFooterModal() {
      if (!requireLayoutFeatureAllowed('header-footer')) return;
      const editor = $('#editor');
      if ((!editor && !document.body.classList.contains('docx-mode')) || window.DocFlow.currentMode !== 'edit') {
        showToast('Open a document in edit mode to configure header and footer', 'warning');
        return;
      }

      const headerInput = $('#hfHeaderText');
      const footerInput = $('#hfFooterText');
      const headerCheck = $('#hfEnableHeaderCheck');
      const footerCheck = $('#hfEnableFooterCheck');

      if (document.body.classList.contains('docx-mode') && window.DocEditor) {
        const hSource = document.querySelector('#wordpageApp .page-header .hf-area');
        const fSource = document.querySelector('#wordpageApp .page-footer .hf-area');
        if (headerInput) headerInput.value = hSource ? hSource.textContent.trim() : '';
        if (footerInput) footerInput.value = fSource ? fSource.textContent.trim() : '';
        if (headerCheck) headerCheck.checked = true;
        if (footerCheck) footerCheck.checked = true;
        window.DocFlow.UI?.openModal?.('#headerFooterModal');
        return;
      }

      const activeTab = window.DocFlow.UI?.Tabs?.get(window.DocFlow.UI.Tabs.activeId);
      const docTitle = activeTab?.name || 'Document Header';

      const existingHeader = editor.querySelector('.doc-header-area, .df-page-header');
      const existingFooter = editor.querySelector('.doc-footer-area, .df-page-footer');

      if (headerInput) {
        headerInput.value = existingHeader ? (existingHeader.querySelector('.doc-header-editable')?.textContent || '').trim() : '';
      }
      if (footerInput) {
        footerInput.value = existingFooter ? (existingFooter.querySelector('.doc-footer-editable')?.textContent || '').trim() : '';
      }
      if (headerCheck) headerCheck.checked = true;
      if (footerCheck) footerCheck.checked = true;

      window.DocFlow.UI?.openModal?.('#headerFooterModal');
    }

    function createHeaderNode(titleText) {
      const header = document.createElement('header');
      header.className = 'doc-header-area df-page-header';
      header.contentEditable = 'false';
      header.setAttribute('contenteditable', 'false');
      const val = titleText !== undefined && titleText !== null ? titleText.trim() : '';
      header.innerHTML = `
        <button type="button" class="df-hf-delete-btn" tabindex="-1" title="Remove Header" contenteditable="false"><i class="fas fa-times"></i></button>
        <div class="doc-header-editable" contenteditable="true" spellcheck="false" data-placeholder="Type Header..." title="Click to write header text (Press Enter for new line)">${escHtml(val)}</div>`;

      // Prevent non-editable parts of header container or buttons from focusing editor or opening keyboard on mobile (Issue 1)
      const preventUnwantedMobileKeyboard = (e) => {
        if (!e.target.closest('.doc-header-editable')) {
          e.stopPropagation();
          if (e.target.closest('.df-hf-delete-btn') || e.type === 'touchstart' || e.type === 'pointerdown' || e.type === 'mousedown') {
            e.preventDefault();
          }
          if (document.activeElement && (document.activeElement.isContentEditable || document.activeElement.closest?.('#editor, [contenteditable="true"]'))) {
            try { document.activeElement.blur(); } catch (_) { }
          }
        }
      };
      header.addEventListener('touchstart', preventUnwantedMobileKeyboard, { passive: false });
      header.addEventListener('pointerdown', preventUnwantedMobileKeyboard);
      header.addEventListener('mousedown', preventUnwantedMobileKeyboard);

      const editable = header.querySelector('.doc-header-editable');
      editable?.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
          e.preventDefault();
          e.stopPropagation();
          document.execCommand('insertLineBreak');
        }
      });
      return header;
    }

    function createFooterNode(footText) {
      const footer = document.createElement('footer');
      footer.className = 'doc-footer-area df-page-footer';
      footer.contentEditable = 'false';
      footer.setAttribute('contenteditable', 'false');
      const val = footText !== undefined && footText !== null ? footText.trim() : '';
      footer.innerHTML = `
        <button type="button" class="df-hf-delete-btn" tabindex="-1" title="Remove Footer" contenteditable="false"><i class="fas fa-times"></i></button>
        <div class="doc-footer-editable" contenteditable="true" spellcheck="false" data-placeholder="Type Footer..." title="Click to write footer text (Press Enter for new line)">${escHtml(val)}</div>`;

      // Prevent non-editable parts of footer container or buttons from focusing editor or opening keyboard on mobile (Issue 1)
      const preventUnwantedMobileKeyboard = (e) => {
        if (!e.target.closest('.doc-footer-editable')) {
          e.stopPropagation();
          if (e.target.closest('.df-hf-delete-btn') || e.type === 'touchstart' || e.type === 'pointerdown' || e.type === 'mousedown') {
            e.preventDefault();
          }
          if (document.activeElement && (document.activeElement.isContentEditable || document.activeElement.closest?.('#editor, [contenteditable="true"]'))) {
            try { document.activeElement.blur(); } catch (_) { }
          }
        }
      };
      footer.addEventListener('touchstart', preventUnwantedMobileKeyboard, { passive: false });
      footer.addEventListener('pointerdown', preventUnwantedMobileKeyboard);
      footer.addEventListener('mousedown', preventUnwantedMobileKeyboard);

      const editable = footer.querySelector('.doc-footer-editable');
      editable?.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
          e.preventDefault();
          e.stopPropagation();
          document.execCommand('insertLineBreak');
        }
      });
      return footer;
    }

    // Global listener to ensure Enter always adds a line break inside header/footer editable areas
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        const activeEditable = e.target.closest?.('.doc-header-editable, .doc-footer-editable');
        if (activeEditable) {
          e.preventDefault();
          e.stopPropagation();
          document.execCommand('insertLineBreak');
        }
      }
    });

    // Auto-save changes in header and footer (Bug 3)
    document.addEventListener('input', (e) => {
      if (e.target.closest('.doc-header-editable, .doc-footer-editable')) {
        window.DocFlow.Editor?.notifyChange?.();
        window.DocFlow.UI?.Tabs?.saveCurrent?.();
      }
    });
    document.addEventListener('blur', (e) => {
      if (e.target.closest?.('.doc-header-editable, .doc-footer-editable')) {
        window.DocFlow.Editor?.notifyChange?.();
        window.DocFlow.UI?.Tabs?.saveCurrent?.();
      }
    }, true);

    function applyHeaderFooterAction() {
      if (document.body.classList.contains('docx-mode') && window.DocEditor) {
        const wantHeader = $('#hfEnableHeaderCheck')?.checked;
        const wantFooter = $('#hfEnableFooterCheck')?.checked;
        const headerText = ($('#hfHeaderText')?.value || '').trim();
        const footerText = ($('#hfFooterText')?.value || '').trim();

        if (wantHeader) {
          const hSource = document.querySelector('#wordpageApp .page-header .hf-area');
          if (hSource && headerText) {
            hSource.innerHTML = headerText;
            hSource.classList.remove('empty-hf');
          }
          window.DocEditor.setHeader(true);
        } else {
          window.DocEditor.setHeader(false);
        }
        if (wantFooter) {
          const fSource = document.querySelector('#wordpageApp .page-footer .hf-area');
          if (fSource && footerText) {
            fSource.innerHTML = footerText;
            fSource.classList.remove('empty-hf');
          }
          window.DocEditor.setFooter(true);
        } else {
          window.DocEditor.setFooter(false);
        }
        window.DocFlow.UI?.closeModal?.('#headerFooterModal');
        showToast('Header & Footer applied', 'success');
        return;
      }

      const editor = $('#editor');
      if (!editor) return;
      const wantHeader = $('#hfEnableHeaderCheck')?.checked;
      const wantFooter = $('#hfEnableFooterCheck')?.checked;
      const headerText = ($('#hfHeaderText')?.value || '').trim();
      const footerText = ($('#hfFooterText')?.value || '').trim();
      const isAllPages = $('#hfScopeAll')?.checked;

      if (!wantHeader && !wantFooter) {
        showToast('Please check either Header or Footer to apply', 'warning');
        return;
      }

      window.DocFlow.Editor?.saveSnapshot?.(true);

      // Clean existing headers and footers
      if (wantHeader) {
        editor.querySelectorAll('.doc-header-area, .df-page-header').forEach(el => el.remove());
      }
      if (wantFooter) {
        editor.querySelectorAll('.doc-footer-area, .df-page-footer').forEach(el => el.remove());
      }

      if (isAllPages) {
        const existingPages = Array.from(editor.querySelectorAll('.df-page'));
        if (existingPages.length > 0) {
          existingPages.forEach((p, idx) => {
            p.classList.add('has-header-footer');
            let body = p.querySelector('.df-page-body, .doc-content-body');
            if (!body) {
              body = document.createElement('div');
              body.className = 'df-page-body doc-content-body';
              body.contentEditable = 'true';
              const toMove = Array.from(p.childNodes).filter(n =>
                !(n.nodeType === 1 && (n.classList.contains('doc-header-area') || n.classList.contains('doc-footer-area') || n.classList.contains('df-page-header') || n.classList.contains('df-page-footer') || n.classList.contains('doc-watermark-overlay')))
              );
              toMove.forEach(n => body.appendChild(n));
              p.appendChild(body);
            }
            if (wantHeader) p.insertBefore(createHeaderNode(headerText), p.firstChild);
            if (wantFooter) p.appendChild(createFooterNode(footerText));
          });
        } else {
          // Wrap content in page with top header, middle body, bottom footer
          const p = editor.querySelector('.editor-page') || editor;
          p.classList.add('has-header-footer');
          let body = p.querySelector('.df-page-body, .doc-content-body');
          if (!body) {
            body = document.createElement('div');
            body.className = 'df-page-body doc-content-body';
            body.contentEditable = 'true';
            const toMove = Array.from(p.childNodes).filter(n =>
              !(n.nodeType === 1 && (n.classList.contains('doc-header-area') || n.classList.contains('doc-footer-area') || n.classList.contains('df-page-header') || n.classList.contains('df-page-footer') || n.classList.contains('doc-watermark-overlay')))
            );
            if (toMove.length === 0) {
              body.innerHTML = '<p><br></p>';
            } else {
              toMove.forEach(n => body.appendChild(n));
            }
            p.appendChild(body);
          }
          if (wantHeader) p.insertBefore(createHeaderNode(headerText), p.firstChild);
          if (wantFooter) p.appendChild(createFooterNode(footerText));
        }
      } else {
        // Single Page: Apply to editor page with proper top/middle/bottom flex layout
        const p = editor.querySelector('.editor-page') || editor;
        p.classList.add('has-header-footer');
        let body = p.querySelector('.df-page-body, .doc-content-body');
        if (!body) {
          body = document.createElement('div');
          body.className = 'df-page-body doc-content-body';
          body.contentEditable = 'true';
          const toMove = Array.from(p.childNodes).filter(n =>
            !(n.nodeType === 1 && (n.classList.contains('doc-header-area') || n.classList.contains('doc-footer-area') || n.classList.contains('df-page-header') || n.classList.contains('df-page-footer') || n.classList.contains('doc-watermark-overlay')))
          );
          if (toMove.length === 0) {
            body.innerHTML = '<p><br></p>';
          } else {
            toMove.forEach(n => body.appendChild(n));
          }
          p.appendChild(body);
        }
        if (wantHeader) p.insertBefore(createHeaderNode(headerText), p.firstChild);
        if (wantFooter) p.appendChild(createFooterNode(footerText));
      }

      window.DocFlow.Editor?.saveSnapshot?.(true);
      window.DocFlow.Editor?.notifyChange?.();
      window.DocFlow.UI?.closeModal?.('#headerFooterModal');
      showToast(`Header & Footer applied (${isAllPages ? 'All Pages' : 'Single Page'})`, 'success');
    }

    $('#layoutHeaderFooterBtn')?.addEventListener('click', (e) => {
      e.stopPropagation();
      if (!requireLayoutFeatureAllowed('header-footer')) return;
      const pop = $('#layoutHeaderFooterPopover');
      const btn = $('#layoutHeaderFooterBtn');
      if (pop?.classList.contains('show')) {
        pop.classList.remove('show');
      } else if (pop && btn) {
        window.DocFlow.UI?.positionPopover?.(btn, pop);
      }
    });

    $('#hfMenuConfigureBtn')?.addEventListener('click', () => {
      $('#layoutHeaderFooterPopover')?.classList.remove('show');
      openHeaderFooterModal();
    });

    $('#hfMenuAddHeaderBtn')?.addEventListener('click', () => {
      $('#layoutHeaderFooterPopover')?.classList.remove('show');
      openHeaderFooterModal();
      if ($('#hfEnableHeaderCheck')) $('#hfEnableHeaderCheck').checked = true;
      if ($('#hfEnableFooterCheck')) $('#hfEnableFooterCheck').checked = false;
    });

    $('#hfMenuAddFooterBtn')?.addEventListener('click', () => {
      $('#layoutHeaderFooterPopover')?.classList.remove('show');
      openHeaderFooterModal();
      if ($('#hfEnableHeaderCheck')) $('#hfEnableHeaderCheck').checked = false;
      if ($('#hfEnableFooterCheck')) $('#hfEnableFooterCheck').checked = true;
    });

    function removeDocxHeaderFooter(removeH, removeF) {
      if (!document.body.classList.contains('docx-mode') || !window.DocEditor) return false;
      if (removeH) {
        const hSource = document.querySelector('#wordpageApp .page-header .hf-area');
        if (hSource) { hSource.innerHTML = ''; hSource.classList.add('empty-hf'); }
        window.DocEditor.setHeader(false);
      }
      if (removeF) {
        const fSource = document.querySelector('#wordpageApp .page-footer .hf-area');
        if (fSource) { fSource.innerHTML = ''; fSource.classList.add('empty-hf'); }
        window.DocEditor.setFooter(false);
      }
      return true;
    }

    $('#hfMenuRemoveHeaderBtn')?.addEventListener('click', () => {
      $('#layoutHeaderFooterPopover')?.classList.remove('show');
      if (removeDocxHeaderFooter(true, false)) {
        showToast('Header removed', 'info');
        return;
      }
      const ed = $('#editor');
      if (!ed) return;
      window.DocFlow.Editor?.saveSnapshot?.(true);
      ed.querySelectorAll('.doc-header-area, .df-page-header').forEach(el => el.remove());
      window.DocFlow.Editor?.saveSnapshot?.(true);
      window.DocFlow.Editor?.notifyChange?.();
      showToast('Header removed', 'info');
    });

    $('#hfMenuRemoveFooterBtn')?.addEventListener('click', () => {
      $('#layoutHeaderFooterPopover')?.classList.remove('show');
      if (removeDocxHeaderFooter(false, true)) {
        showToast('Footer removed', 'info');
        return;
      }
      const ed = $('#editor');
      if (!ed) return;
      window.DocFlow.Editor?.saveSnapshot?.(true);
      ed.querySelectorAll('.doc-footer-area, .df-page-footer').forEach(el => el.remove());
      window.DocFlow.Editor?.saveSnapshot?.(true);
      window.DocFlow.Editor?.notifyChange?.();
      showToast('Footer removed', 'info');
    });

    $('#hfMenuRemoveBothBtn')?.addEventListener('click', () => {
      $('#layoutHeaderFooterPopover')?.classList.remove('show');
      if (removeDocxHeaderFooter(true, true)) {
        showToast('Headers and footers removed', 'info');
        return;
      }
      const ed = $('#editor');
      if (!ed) return;
      window.DocFlow.Editor?.saveSnapshot?.(true);
      ed.querySelectorAll('.doc-header-area, .df-page-header, .doc-footer-area, .df-page-footer').forEach(el => el.remove());
      window.DocFlow.Editor?.saveSnapshot?.(true);
      window.DocFlow.Editor?.notifyChange?.();
      showToast('Headers and footers removed', 'info');
    });

    $('#headerFooterCloseBtn')?.addEventListener('click', () => window.DocFlow.UI?.closeModal?.('#headerFooterModal'));
    $('#headerFooterCancelBtn')?.addEventListener('click', () => window.DocFlow.UI?.closeModal?.('#headerFooterModal'));
    $('#headerFooterApplyBtn')?.addEventListener('click', applyHeaderFooterAction);

    $('#hfRemoveHeaderBtn')?.addEventListener('click', () => {
      if (removeDocxHeaderFooter(true, false)) {
        window.DocFlow.UI?.closeModal?.('#headerFooterModal');
        showToast('Header removed', 'info');
        return;
      }
      const ed = $('#editor');
      if (!ed) return;
      window.DocFlow.Editor?.saveSnapshot?.(true);
      ed.querySelectorAll('.doc-header-area, .df-page-header').forEach(el => el.remove());
      window.DocFlow.Editor?.saveSnapshot?.(true);
      window.DocFlow.Editor?.notifyChange?.();
      window.DocFlow.UI?.closeModal?.('#headerFooterModal');
      showToast('Header removed', 'info');
    });

    $('#hfRemoveFooterBtn')?.addEventListener('click', () => {
      if (removeDocxHeaderFooter(false, true)) {
        window.DocFlow.UI?.closeModal?.('#headerFooterModal');
        showToast('Footer removed', 'info');
        return;
      }
      const ed = $('#editor');
      if (!ed) return;
      window.DocFlow.Editor?.saveSnapshot?.(true);
      ed.querySelectorAll('.doc-footer-area, .df-page-footer').forEach(el => el.remove());
      window.DocFlow.Editor?.saveSnapshot?.(true);
      window.DocFlow.Editor?.notifyChange?.();
      window.DocFlow.UI?.closeModal?.('#headerFooterModal');
      showToast('Footer removed', 'info');
    });

    $('#hfRemoveAllBtn')?.addEventListener('click', () => {
      if (removeDocxHeaderFooter(true, true)) {
        window.DocFlow.UI?.closeModal?.('#headerFooterModal');
        showToast('Headers and footers removed', 'info');
        return;
      }
      const ed = $('#editor');
      if (!ed) return;
      window.DocFlow.Editor?.saveSnapshot?.(true);
      ed.querySelectorAll('.doc-header-area, .df-page-header, .doc-footer-area, .df-page-footer').forEach(el => el.remove());
      window.DocFlow.Editor?.saveSnapshot?.(true);
      window.DocFlow.Editor?.notifyChange?.();
      window.DocFlow.UI?.closeModal?.('#headerFooterModal');
      showToast('Headers and footers removed', 'info');
    });

    const handleHfDelete = (e) => {
      const delBtn = e.target.closest('.df-hf-delete-btn');
      if (delBtn) {
        e.preventDefault();
        e.stopPropagation();
        if (document.activeElement && (document.activeElement.isContentEditable || document.activeElement.closest?.('#editor, [contenteditable="true"]'))) {
          try { document.activeElement.blur(); } catch (_) { }
        }
        const headerOrFooter = delBtn.closest('.doc-header-area, .doc-footer-area, .df-page-header, .df-page-footer');
        if (headerOrFooter) {
          window.DocFlow.Editor?.saveSnapshot?.(true);
          const isH = headerOrFooter.classList.contains('doc-header-area') || headerOrFooter.classList.contains('df-page-header');
          headerOrFooter.remove();
          window.DocFlow.Editor?.saveSnapshot?.(true);
          window.DocFlow.Editor?.notifyChange?.();
          showToast((isH ? 'Header' : 'Footer') + ' removed', 'info');
        }
      }
    };

    document.addEventListener('click', (e) => {
      if (!e.target.closest('#layoutHeaderFooterDropdownWrap')) {
        $('#layoutHeaderFooterPopover')?.classList.remove('show');
      }
      handleHfDelete(e);
    });
    document.addEventListener('touchstart', handleHfDelete, { passive: false });
    document.addEventListener('pointerdown', handleHfDelete);

    $('#layoutPageBgBtn')?.addEventListener('click', () => {
      if (!requireLayoutFeatureAllowed('pageColor')) return;
      $('#layoutPageBgInput')?.click();
    });
    $('#layoutPageBgInput')?.addEventListener('input', e => {
      if (isPptxDocument() || isPdfExtensionDoc()) return;
      const color = e.target.value;
      document.documentElement.style.setProperty('--excel-sheet-bg', color);
      const page = $('.editor-page');
      if (page) {
        page.style.setProperty('background-color', color, 'important');
        page.style.setProperty('--excel-sheet-bg', color);
        page.style.backgroundColor = color;
      }
      const wrap = $('#editorWrap');
      if (wrap && wrap.classList.contains('full-size-active')) {
        wrap.style.setProperty('background-color', color, 'important');
      }
      const wpApp = $('#wordpageApp');
      if (wpApp && document.body.classList.contains('docx-mode')) {
        wpApp.style.setProperty('--docx-page-bg', color);
      }
      const excelContainer = document.querySelector('.excel-spreadsheet-container');
      if (excelContainer) {
        excelContainer.style.setProperty('background-color', color, 'important');
        excelContainer.style.setProperty('--excel-sheet-bg', color);
        const viewport = excelContainer.querySelector('.excel-sheet-viewport');
        if (viewport) {
          viewport.style.setProperty('background-color', color, 'important');
          viewport.style.setProperty('--excel-sheet-bg', color);
        }
        const gridTable = excelContainer.querySelector('.excel-grid-table');
        if (gridTable) {
          gridTable.style.setProperty('background-color', color, 'important');
          gridTable.style.setProperty('--excel-sheet-bg', color);
        }
      }
      updateLayoutSetting('pageColor', color);
    });
    $('#layoutPageBgInput')?.addEventListener('change', e => {
      if (!requireLayoutFeatureAllowed('pageColor')) return;
      window.DocFlow.Editor?.saveSnapshot?.(true);
      window.DocFlow.Editor?.notifyChange?.();
      updateLayoutSetting('pageColor', e.target.value);
      showToast(`Page background color set to ${e.target.value}`, 'info');
    });

    $('#layoutPageBorderBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      const pop = $('#pageBorderPopover');
      const btn = $('#layoutPageBorderBtn');
      if (pop?.classList.contains('show')) {
        pop.classList.remove('show');
      } else if (pop && btn) {
        window.DocFlow.UI.positionPopover(btn, pop);
      }
    });

    $('#customPageBorderOpt')?.addEventListener('click', () => {
      $('#pageBorderPopover')?.classList.remove('show');
      openModal('#customPageBorderModal');
    });

    $$('#pageBorderPopover .margin-opt-item:not(#customPageBorderOpt)').forEach(item => {
      item.addEventListener('click', () => {
        const borderStyle = item.dataset.border;
        if (document.body.classList.contains('docx-mode') && window.DocEditor?.setPageBorder) {
          window.DocEditor.setPageBorder(borderStyle);
          $$('#pageBorderPopover .margin-opt-item').forEach(el => el.classList.remove('active'));
          item.classList.add('active');
          window.DocFlow.Editor?.notifyChange();
          updateLayoutSetting('pageBorder', borderStyle);
          showToast(`Page Border: ${borderStyle}`, 'info');
          $('#pageBorderPopover')?.classList.remove('show');
          return;
        }
        const page = $('.editor-page');
        if (page) {
          window.DocFlow.Editor?.saveSnapshot?.();
          page.style.border = '';
          page.style.borderRadius = '';
          page.classList.remove('page-border-box', 'page-border-shadow', 'page-border-double');
          if (borderStyle === 'box') page.classList.add('page-border-box');
          else if (borderStyle === 'shadow') page.classList.add('page-border-shadow');
          else if (borderStyle === 'double') page.classList.add('page-border-double');
          $$('#pageBorderPopover .margin-opt-item').forEach(el => el.classList.remove('active'));
          item.classList.add('active');
          window.DocFlow.Editor?.notifyChange();
          updateLayoutSetting('pageBorder', borderStyle);
          showToast(`Page Border: ${borderStyle}`, 'info');
        }
        $('#pageBorderPopover')?.classList.remove('show');
      });
    });

    $('#layoutTextDirBtn')?.addEventListener('click', () => {
      const wp = $('#wordpageApp');
      if (document.body.classList.contains('docx-mode') && wp) {
        const isRtl = wp.classList.toggle('dir-rtl');
        window.DocEditor?.setTextDir?.(isRtl);
        $('#layoutTextDirBtn')?.classList.toggle('active', isRtl);
        showToast(isRtl ? 'Text Direction: Right-to-Left (RTL)' : 'Text Direction: Left-to-Right (LTR)', 'info');
        return;
      }
      const page = $('.editor-page');
      if (page) {
        const isRtl = page.classList.toggle('dir-rtl');
        $('#layoutTextDirBtn')?.classList.toggle('active', isRtl);
        showToast(isRtl ? 'Text Direction: Right-to-Left (RTL)' : 'Text Direction: Left-to-Right (LTR)', 'info');
      }
    });

    // 6. View Ribbon Panel Controls (Problem 3: Comments, Proofing & Lock Protection)
    $('#viewToggleStatusbarBtn')?.addEventListener('click', () => {
      if (window.DocFlow.currentMode === 'empty') {
        showToast('Status bar is permanently displayed on Home screen', 'info');
      }
      const isHidden = document.body.classList.toggle('editor-statusbar-hidden');
      $('#viewToggleStatusbarBtn')?.classList.toggle('active', isHidden);
      showToast(isHidden ? 'Status bar hidden (in editors only)' : 'Status bar visible', 'info');
    });

    // Problem 3: Comment on any line/word with dull highlight & hover/click popover
    $('#viewAddCommentBtn')?.addEventListener('click', () => {
      if (window.DocFlow.currentMode !== 'edit') {
        showToast('Open a document in edit mode to add comments', 'info');
        return;
      }
      const sel = window.getSelection();
      let text = sel?.toString().trim();
      let range = null;
      if (sel && sel.rangeCount > 0) range = sel.getRangeAt(0);

      if (!text || !range) {
        showToast('Select text or words in the document to comment on', 'info');
        return;
      }

      window.DocFlow.UI?.showPromptModal?.({
        title: 'Add Document Comment',
        message: `Enter comment for "${text.length > 30 ? text.substring(0, 30) + '...' : text}":`,
        defaultValue: '',
        placeholder: 'Write your comment or review note...',
        confirmText: 'Add Comment',
        onConfirm: commentText => {
          if (!commentText || !commentText.trim()) return;
          const mark = document.createElement('mark');
          mark.className = 'df-comment-highlight';
          mark.dataset.comment = commentText.trim();
          mark.dataset.author = 'Reviewer';
          mark.dataset.time = new Date().toLocaleString([], { dateStyle: 'short', timeStyle: 'short' });
          mark.title = `Comment: ${commentText.trim()} (Click or hover to view)`;

          // Trim trailing whitespace or newlines from range so highlight covers strictly the word
          while (range.toString().endsWith(' ') || range.toString().endsWith('\n') || range.toString().endsWith('\r') || range.toString().endsWith('\t')) {
            try {
              range.setEnd(range.endContainer, range.endOffset - 1);
            } catch (_) {
              break;
            }
          }

          try {
            range.surroundContents(mark);
          } catch (_) {
            const span = document.createElement('span');
            span.appendChild(range.extractContents());
            mark.appendChild(span);
            range.insertNode(mark);
          }

          // Ensure an inline text node with zero-width space directly follows the mark on the exact same line
          let afterNode = mark.nextSibling;
          if (!afterNode || afterNode.nodeType !== Node.TEXT_NODE) {
            afterNode = document.createTextNode('\u200B');
            mark.parentNode.insertBefore(afterNode, mark.nextSibling);
          } else if (!afterNode.textContent || afterNode.textContent === '') {
            afterNode.textContent = '\u200B';
          }

          // Give focus back to the editor and position caret directly in front of the commented word
          if (document.body.classList.contains('docx-mode') && window.DocEditor?.focus) {
            window.DocEditor.focus();
          } else {
            const ed = $('#editor');
            if (ed) ed.focus();
          }

          const sel = window.getSelection();
          if (sel) {
            const afterRange = document.createRange();
            afterRange.setStart(afterNode, afterNode.textContent.length);
            afterRange.collapse(true);
            sel.removeAllRanges();
            sel.addRange(afterRange);
          }

          if (document.body.classList.contains('docx-mode')) window.DocEditor?.repaginate?.();
          window.DocFlow.Editor?.notifyChange?.();
          showToast('Comment added! Type in front of the word to continue.', 'success');
        }
      });
    });

    let activeCommentPopover = null;
    function showCommentPopover(el) {
      if (activeCommentPopover) activeCommentPopover.remove();
      const commentText = el.dataset.comment || '';
      const author = el.dataset.author || 'Reviewer';
      const time = el.dataset.time || '';

      const popover = document.createElement('div');
      popover.className = 'df-comment-popover';
      popover.innerHTML = `
        <div class="df-comment-pop-header">
          <span><i class="fas fa-comment-dots" style="color:#f59e0b;margin-right:4px;"></i><strong>${escHtml(author)}</strong></span>
          <span>${escHtml(time)}</span>
        </div>
        <div class="df-comment-pop-body">${escHtml(commentText)}</div>
        <div class="df-comment-pop-actions">
          <button type="button" class="df-comment-resolve-btn" title="Resolve and remove this comment"><i class="fas fa-check"></i> Resolve / Delete</button>
        </div>
      `;
      document.body.appendChild(popover);
      activeCommentPopover = popover;

      const rect = el.getBoundingClientRect();
      let top = rect.bottom + 6;
      let left = rect.left;
      if (top + popover.offsetHeight > window.innerHeight - 10) {
        top = rect.top - popover.offsetHeight - 6;
      }
      if (left + 270 > window.innerWidth - 10) {
        left = window.innerWidth - 280;
      }
      popover.style.top = Math.max(10, top) + 'px';
      popover.style.left = Math.max(10, left) + 'px';

      popover.querySelector('.df-comment-resolve-btn')?.addEventListener('click', e => {
        e.stopPropagation();
        const parent = el.parentNode;
        while (el.firstChild) parent.insertBefore(el.firstChild, el);
        el.remove();
        popover.remove();
        activeCommentPopover = null;
        window.DocFlow.Editor?.notifyChange?.();
        showToast('Comment resolved and removed', 'info');
      });
    }

    // Problem 1.b: Comments appear ONLY when user clicks on or places cursor over commented text (no hover)
    document.addEventListener('click', e => {
      const commentEl = e.target.closest('.df-comment-highlight');
      if (commentEl) {
        e.stopPropagation();
        showCommentPopover(commentEl);
      } else if (!e.target.closest('.df-comment-popover')) {
        if (activeCommentPopover) {
          activeCommentPopover.remove();
          activeCommentPopover = null;
        }
      }
    });

    document.addEventListener('selectionchange', () => {
      if (document.activeElement && document.activeElement.closest('#editor, #workspace .doc-flow')) {
        const sel = window.getSelection();
        if (sel && sel.rangeCount > 0) {
          let node = sel.anchorNode;
          if (node) {
            if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;
            const commentEl = node?.closest?.('.df-comment-highlight');
            if (commentEl) {
              showCommentPopover(commentEl);
            }
          }
        }
      }
    });

    // Problem 3: Grammar & Spelling Inspector
    $('#viewSpellCheckBtn')?.addEventListener('click', () => {
      const isDocx = document.body.classList.contains('docx-mode');
      const editor = $('#editor');
      if ((!editor && !isDocx) || window.DocFlow.currentMode !== 'edit') {
        showToast('Open a document in edit mode to run Grammar & Spelling check', 'info');
        return;
      }
      const text = isDocx
        ? (window.DocEditor?.getPlainText?.() || Array.from(document.querySelectorAll('#workspace .doc-flow')).map(f => f.innerText || '').join('\n'))
        : (editor.innerText || '');
      if (!text.trim()) {
        showToast('Document is empty — nothing to check', 'info');
        return;
      }

      const issues = [];
      const repeatedRegex = /\b([a-zA-Z]{2,})\s+\1\b/gi;
      let match;
      while ((match = repeatedRegex.exec(text)) !== null) {
        issues.push({
          type: 'Repeated Word',
          phrase: match[0],
          suggestion: match[1],
          desc: `Word "${match[1]}" is repeated consecutively.`
        });
      }
      const typoDict = {
        'teh': 'the', 'recieve': 'receive', 'seperate': 'separate', 'untill': 'until',
        'occured': 'occurred', 'definately': 'definitely', 'goverment': 'government',
        'writting': 'writing', 'grammer': 'grammar', 'truely': 'truly', 'wierd': 'weird',
        'accomodate': 'accommodate', 'adress': 'address', 'calender': 'calendar'
      };
      Object.entries(typoDict).forEach(([bad, good]) => {
        const reg = new RegExp(`\\b${bad}\\b`, 'gi');
        if (reg.test(text)) {
          issues.push({
            type: 'Spelling Error',
            phrase: bad,
            suggestion: good,
            desc: `Probable spelling mistake: replace "${bad}" with "${good}".`
          });
        }
      });

      const capRegex = /[.!?]\s+([a-z])/g;
      while ((match = capRegex.exec(text)) !== null) {
        issues.push({
          type: 'Capitalization',
          phrase: match[0],
          suggestion: match[0].toUpperCase(),
          desc: 'Sentences should begin with a capital letter.'
        });
      }

      const listContainer = $('#spellCheckList');
      const badge = $('#spellCheckCountBadge');
      if (!listContainer) return;

      if (issues.length === 0) {
        listContainer.innerHTML = '<div style="padding:24px;text-align:center;color:#10b981;font-weight:600;"><i class="fas fa-circle-check" style="font-size:24px;display:block;margin-bottom:8px;"></i>No spelling or grammar issues found! Document looks clean.</div>';
        if (badge) badge.textContent = '0 issues detected';
      } else {
        if (badge) badge.textContent = `${issues.length} issue(s) detected`;
        listContainer.innerHTML = issues.map((iss, i) => `
          <div class="spell-issue-card" style="background:var(--bg-secondary);border:1px solid var(--border);border-left:4px solid #10b981;border-radius:6px;padding:12px;display:flex;justify-content:space-between;align-items:center;gap:12px;">
            <div>
              <div style="font-size:11px;font-weight:700;color:#10b981;text-transform:uppercase;">${escHtml(iss.type)}</div>
              <div style="font-size:13px;font-weight:600;margin:2px 0;">Found: <span style="color:#ef4444;text-decoration:underline wavy #ef4444;">${escHtml(iss.phrase)}</span> &rarr; Suggestion: <strong style="color:#10b981;">${escHtml(iss.suggestion)}</strong></div>
              <div style="font-size:12px;color:var(--text-muted);">${escHtml(iss.desc)}</div>
            </div>
            <button class="modal-btn" style="flex-shrink:0;font-size:11.5px;padding:5px 10px;" onclick="window._fixSpellWord('${escHtml(iss.phrase)}', '${escHtml(iss.suggestion)}')">Replace</button>
          </div>
        `).join('');
      }

      window.DocFlow.UI?.openModal?.('#spellCheckModal');
    });

    window._fixSpellWord = (bad, good) => {
      const regex = new RegExp(`\\b${bad}\\b`, 'g');
      if (document.body.classList.contains('docx-mode')) {
        const flows = Array.from(document.querySelectorAll('#workspace .doc-flow'));
        flows.forEach(flow => {
          flow.innerHTML = flow.innerHTML.replace(regex, good);
        });
        window.DocEditor?.repaginate?.(true);
      } else {
        const editor = $('#editor');
        if (!editor) return;
        editor.innerHTML = editor.innerHTML.replace(regex, good);
      }
      window.DocFlow.Editor?.notifyChange?.();
      showToast(`Replaced "${bad}" with "${good}"`, 'success');
      $('#viewSpellCheckBtn')?.click();
    };

    $('#spellCheckCloseBtn')?.addEventListener('click', () => window.DocFlow.UI?.closeModal?.('#spellCheckModal'));
    $('#spellCheckDoneBtn')?.addEventListener('click', () => window.DocFlow.UI?.closeModal?.('#spellCheckModal'));

    function updateWordOnlyTools(tab) {
      const activeTab = tab || window.DocFlow.UI?.Tabs?.get?.(window.DocFlow.UI.Tabs.activeId);
      const name = (activeTab?.name || '').toLowerCase();
      const type = (activeTab?.fileType || '').toLowerCase();
      const isWord = (name.endsWith('.docx') || name.endsWith('.doc') || type === 'docx' || type === 'doc' || type === 'word') &&
        !name.endsWith('.xlsx') && !name.endsWith('.xls') && !name.endsWith('.csv') &&
        !name.endsWith('.pptx') && !name.endsWith('.ppt') && !name.endsWith('.pdf') &&
        !name.endsWith('.html') && !name.endsWith('.htm') && !name.endsWith('.md') && !name.endsWith('.txt');
      const hfBtn = $('#layoutHeaderFooterBtn');
      if (hfBtn) {
        hfBtn.style.display = 'inline-flex';
      }
    }
    window.DocFlow.updateWordOnlyTools = updateWordOnlyTools;

    // Problem 3: Lock & Protect Document (c.txt Issue 1.a)
    function updateDocLockUI(tab) {
      const editor = $('#editor');
      const btn = $('#viewProtectDocBtn');
      updateWordOnlyTools(tab);
      if (!tab) {
        if (btn) {
          btn.innerHTML = '<i class="fas fa-lock" style="color:#e11d48;"></i> <span>Protect Doc</span>';
          btn.classList.remove('active');
          btn.title = 'Lock & Protect Document with Password/PIN';
        }
        return;
      }
      const isLocked = !!(tab.isLocked || FileLockStore.isLockedSync(tab.name));
      tab.isLocked = isLocked;
      if (isLocked) {
        if (editor) editor.contentEditable = 'false';
        if (document.body.classList.contains('docx-mode') && window.DocEditor?.setReadOnly) {
          window.DocEditor.setReadOnly(true);
        }
        if (btn) {
          btn.innerHTML = '<i class="fas fa-lock-open" style="color:#10b981;"></i> <span>Unlock Doc</span>';
          btn.classList.add('active');
          btn.title = 'Unlock Protected Document';
        }
      } else {
        if (editor && window.DocFlow.currentMode === 'edit') editor.contentEditable = 'true';
        if (document.body.classList.contains('docx-mode') && window.DocEditor?.setReadOnly) {
          window.DocEditor.setReadOnly(window.DocFlow.currentMode !== 'edit');
        }
        if (btn) {
          btn.innerHTML = '<i class="fas fa-lock" style="color:#e11d48;"></i> <span>Protect Doc</span>';
          btn.classList.remove('active');
          btn.title = 'Lock & Protect Document with Password/PIN';
        }
      }
    }
    window.DocFlow.updateDocLockUI = updateDocLockUI;

    $('#viewProtectDocBtn')?.addEventListener('click', () => {
      const activeTab = window.DocFlow.UI?.Tabs?.get?.(window.DocFlow.UI.Tabs.activeId);
      if (!activeTab || window.DocFlow.currentMode === 'empty') {
        showToast('Please open a document first to lock or protect it', 'warning');
        return;
      }
      const isLocked = !!(activeTab.isLocked || FileLockStore.isLockedSync(activeTab.name));
      if (isLocked) {
        openUnlockDocModal(activeTab);
        return;
      }
      const pinIn = $('#docProtectPinInput');
      if (pinIn) pinIn.value = '';
      window.DocFlow.UI?.openModal?.('#docProtectModal');
      setTimeout(() => pinIn?.focus(), 50);
    });

    $('#docProtectCloseBtn')?.addEventListener('click', () => window.DocFlow.UI?.closeModal?.('#docProtectModal'));
    $('#docProtectCancelBtn')?.addEventListener('click', () => window.DocFlow.UI?.closeModal?.('#docProtectModal'));

    $('#docProtectPinInput')?.addEventListener('keydown', e => {
      if (e.key === 'Enter') {
        e.preventDefault();
        $('#docProtectConfirmBtn')?.click();
      }
    });

    $('#docProtectConfirmBtn')?.addEventListener('click', async () => {
      const activeTab = window.DocFlow.UI?.Tabs?.get?.(window.DocFlow.UI.Tabs.activeId);
      if (!activeTab || window.DocFlow.currentMode === 'empty') {
        showToast('Please open a document first to lock or protect it', 'warning');
        window.DocFlow.UI?.closeModal?.('#docProtectModal');
        return;
      }
      const pin = $('#docProtectPinInput')?.value.trim() || '';
      const docName = activeTab.name;
      const tabIdToClose = activeTab.id;

      // 1. Lock in FileLockStore (IndexedDB & local storage)
      await FileLockStore.lock(docName, pin);

      // 2. Mark in Recent Documents list with current content
      const list = Recent.getAll();
      const rec = list.find(d => d.name.toLowerCase() === docName.toLowerCase());
      const currentContent = (document.body.classList.contains('docx-mode') && window.DocEditor?.getContentHtml)
        ? window.DocEditor.getContentHtml()
        : (activeTab.content || $('#editor')?.innerHTML || '<p><br></p>');
      if (rec) {
        rec.isLocked = true;
        rec.hasPassword = !!pin;
        rec.content = currentContent;
        Recent.saveAll(list);
      } else {
        Recent.add({
          name: docName,
          content: currentContent,
          type: activeTab.fileType || activeTab.type,
          isLocked: true,
          hasPassword: !!pin
        });
      }

      // 3. Save tab content before closing
      window.DocFlow.UI?.Tabs?.saveCurrent?.();

      // 4. Close the modal
      window.DocFlow.UI?.closeModal?.('#docProtectModal');

      // 5. Close the active file automatically from file tabs upon lock (c.txt Issue 1.a)
      window.DocFlow.UI?.Tabs?.close?.(tabIdToClose, true);

      // If no tabs remain open, return to empty / home mode
      if (!window.DocFlow.UI?.Tabs?.list?.length) {
        window.DocFlow.switchMode?.('empty');
        window.DocFlow.switchRibbonTab?.('home');
      }

      Recent.render();
      Recent.renderDropdown();

      // 6. Show correct notification
      showToast(`Document "${docName}" locked and protected successfully. File closed.`, 'success');
    });

    $('#docUnlockCloseBtn')?.addEventListener('click', () => {
      window.DocFlow.UI?.closeModal?.('#docUnlockModal');
      pendingLockedItemToOpen = null;
    });
    $('#docUnlockCancelBtn')?.addEventListener('click', () => {
      window.DocFlow.UI?.closeModal?.('#docUnlockModal');
      pendingLockedItemToOpen = null;
    });

    $('#docUnlockPinInput')?.addEventListener('keydown', e => {
      if (e.key === 'Enter') {
        e.preventDefault();
        $('#docUnlockConfirmBtn')?.click();
      }
    });

    $('#docUnlockConfirmBtn')?.addEventListener('click', async () => {
      const activeTab = window.DocFlow.UI?.Tabs?.get?.(window.DocFlow.UI.Tabs.activeId);
      const targetDoc = pendingLockedItemToOpen || activeTab;
      if (!targetDoc) {
        window.DocFlow.UI?.closeModal?.('#docUnlockModal');
        return;
      }
      const docName = targetDoc.name;
      const entered = $('#docUnlockPinInput')?.value.trim() || '';

      const isCorrect = await FileLockStore.verifyPassword(docName, entered);
      if (!isCorrect) {
        showToast('Incorrect password. Document remains locked.', 'error');
        $('#docUnlockPinInput')?.focus();
        return;
      }

      // Correct password: unlock and open
      await FileLockStore.unlock(docName);
      targetDoc.isLocked = false;
      if (targetDoc.lockPin) delete targetDoc.lockPin;

      // Update matching tab if open
      const openTab = window.DocFlow.UI?.Tabs?.list?.find(t => t.name.toLowerCase() === docName.toLowerCase());
      if (openTab) {
        openTab.isLocked = false;
        if (openTab.lockPin) delete openTab.lockPin;
      }
      if (activeTab && activeTab.name.toLowerCase() === docName.toLowerCase()) {
        activeTab.isLocked = false;
      }

      // Update in Recent list
      const recents = Recent.getAll();
      const rec = recents.find(d => d.name.toLowerCase() === docName.toLowerCase());
      if (rec) {
        rec.isLocked = false;
        Recent.saveAll(recents);
      }
      Recent.render();
      Recent.renderDropdown();

      window.DocFlow.UI?.closeModal?.('#docUnlockModal');
      showToast(`Document "${docName}" unlocked successfully!`, 'success');

      const wasPending = pendingLockedItemToOpen;
      pendingLockedItemToOpen = null;

      if (openTab) {
        window.DocFlow.UI?.Tabs?.switchTo?.(openTab.id);
        updateDocLockUI(openTab);
        window.DocFlow.UI?.Tabs?.render?.();
      } else if (wasPending) {
        if (wasPending.fileObject && window.DocFlow.FileIO?.handleFile) {
          window.DocFlow.FileIO.handleFile(wasPending.fileObject);
        } else {
          Recent._proceedOpenDocument(wasPending);
        }
      } else if (activeTab && activeTab.name.toLowerCase() === docName.toLowerCase()) {
        updateDocLockUI(activeTab);
        window.DocFlow.UI?.Tabs?.render?.();
      } else {
        const itemToOpen = recents.find(d => d.name.toLowerCase() === docName.toLowerCase());
        if (itemToOpen) {
          Recent._proceedOpenDocument(itemToOpen);
        }
      }
    });

    $('#viewHighContrastBtn')?.addEventListener('click', () => {
      const wpApp = $('#wordpageApp');
      if (document.body.classList.contains('docx-mode') && wpApp) {
        const isContrast = wpApp.classList.toggle('high-contrast-mode');
        $('#viewHighContrastBtn')?.classList.toggle('active', isContrast);
        showToast(isContrast ? 'High Contrast Mode: ON' : 'High Contrast: OFF', 'info');
        return;
      }
      const wrap = $('#editorWrap');
      if (wrap) {
        const isContrast = wrap.classList.toggle('high-contrast-mode');
        $('#viewHighContrastBtn')?.classList.toggle('active', isContrast);
        showToast(isContrast ? 'High Contrast Mode: ON' : 'High Contrast: OFF', 'info');
      }
    });

    // 7. Dedicated PPT Ribbon Panel Controls (Issue 4)
    $('#pptNewSlideMenuBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      if (!requirePptxExtensionAction()) return;
      const pop = $('#pptNewSlidePopover');
      const btn = $('#pptNewSlideMenuBtn');
      if (pop?.classList.contains('show')) pop.classList.remove('show');
      else if (pop && btn) window.DocFlow.UI.positionPopover(btn, pop);
    });

    $$('#pptNewSlidePopover .spacing-opt-item[data-ppt-layout]').forEach(item => {
      item.addEventListener('click', () => {
        $('#pptNewSlidePopover')?.classList.remove('show');
        if (!requirePptxExtensionAction()) return;
        const layout = item.dataset.pptLayout || 'blank';
        insertPptSlide(false, layout);
      });
    });

    $('#pptDeleteSlideBtn')?.addEventListener('click', () => {
      if (!requirePptxExtensionAction()) return;
      deletePptSlide(currentActiveSlideIndex);
    });

    $('#pptDuplicateSlideBtn')?.addEventListener('click', () => {
      if (!requirePptxExtensionAction()) return;
      duplicatePptSlide();
    });

    // Presentation Themes & Palettes (Replacing duplicate layout button)
    $('#pptSlideThemeBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      if (!requirePptxExtensionAction()) return;
      const pop = $('#pptSlideThemePopover');
      const btn = $('#pptSlideThemeBtn');
      if (pop?.classList.contains('show')) pop.classList.remove('show');
      else if (pop && btn) window.DocFlow.UI.positionPopover(btn, pop);
    });

    const PPT_THEMES_DICT = {
      ocean: { bg: 'linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%)', text: '#f8fafc', border: '1px solid #3b82f6' },
      emerald: { bg: 'linear-gradient(135deg, #064e3b 0%, #047857 100%)', text: '#f0fdf4', border: '1px solid #10b981' },
      sunset: { bg: 'linear-gradient(135deg, #7c2d12 0%, #ea580c 100%)', text: '#fff7ed', border: '1px solid #f97316' },
      royal: { bg: 'linear-gradient(135deg, #3b0764 0%, #7e22ce 100%)', text: '#faf5ff', border: '1px solid #a855f7' },
      obsidian: { bg: 'linear-gradient(135deg, #18181b 0%, #27272a 100%)', text: '#f4f4f5', border: '1px solid #3f3f46' },
      monochrome: { bg: '#ffffff', text: '#0f172a', border: '2px solid #0f172a' }
    };

    $$('#pptSlideThemePopover .spacing-opt-item[data-ppt-theme]').forEach(item => {
      item.addEventListener('click', () => {
        $('#pptSlideThemePopover')?.classList.remove('show');
        if (!requirePptxExtensionAction()) return;
        const themeKey = item.dataset.pptTheme;
        const theme = PPT_THEMES_DICT[themeKey];
        if (theme) {
          window.DocFlow.Editor?.saveSnapshot?.();
          const slides = document.querySelectorAll('#editor .pptx-slide-wrapper');
          const curSlide = slides[currentActiveSlideIndex] || document.querySelector('#editor .pptx-slide-wrapper');
          const card = curSlide ? (curSlide.querySelector('.pptx-slide-card') || curSlide) : null;
          if (card) {
            card.style.background = theme.bg;
            card.style.color = theme.text;
            card.style.border = theme.border;
            card.querySelectorAll('h1, h2, h3, h4, .slide-title-box, .slide-content-box').forEach(el => el.style.color = theme.text);
            window.DocFlow.Editor?.notifyChange();
            showToast(`Theme applied: ${item.textContent.trim()}`, 'success');
          }
          updateLayoutSetting('slideTheme', themeKey);
        }
        $('#pptSlideThemePopover')?.classList.remove('show');
      });
    });

    $('#pptBgColorBtn')?.addEventListener('click', () => {
      if (!requirePptxExtensionAction()) return;
      $('#pptBgColorInput')?.click();
    });
    $('#pptBgColorInput')?.addEventListener('input', e => {
      if (!isPptxDocument()) return;
      const slides = document.querySelectorAll('#editor .pptx-slide-wrapper');
      const curSlide = slides[currentActiveSlideIndex] || document.querySelector('#editor .pptx-slide-wrapper');
      const card = curSlide ? (curSlide.querySelector('.pptx-slide-card') || curSlide) : null;
      if (card) {
        card.style.backgroundColor = e.target.value;
        window.DocFlow.Editor?.notifyChange();
      }
      updateLayoutSetting('slideColor', e.target.value);
    });
    $('#pptBgColorInput')?.addEventListener('change', e => {
      if (!requirePptxExtensionAction()) return;
      const slides = document.querySelectorAll('#editor .pptx-slide-wrapper');
      const curSlide = slides[currentActiveSlideIndex] || document.querySelector('#editor .pptx-slide-wrapper');
      const card = curSlide ? (curSlide.querySelector('.pptx-slide-card') || curSlide) : null;
      if (card) {
        showToast('Slide background color applied', 'success');
      } else {
        showToast('Select a presentation slide first', 'info');
      }
      updateLayoutSetting('slideColor', e.target.value);
    });

    $('#pptBgImageBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      if (!requirePptxExtensionAction()) return;
      const pop = $('#pptBgImagePopover');
      const btn = $('#pptBgImageBtn');
      if (pop?.classList.contains('show')) pop.classList.remove('show');
      else if (pop && btn) window.DocFlow.UI.positionPopover(btn, pop);
    });

    $('#pptBgUploadDeviceBtn')?.addEventListener('click', () => {
      $('#pptBgFileInput')?.click();
      $('#pptBgImagePopover')?.classList.remove('show');
    });

    $('#pptBgFileInput')?.addEventListener('change', e => {
      if (!requirePptxExtensionAction()) {
        e.target.value = '';
        return;
      }
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = ev => {
        const slides = document.querySelectorAll('#editor .pptx-slide-wrapper');
        const curSlide = slides[currentActiveSlideIndex] || document.querySelector('#editor .pptx-slide-wrapper');
        const card = curSlide ? (curSlide.querySelector('.pptx-slide-card') || curSlide) : null;
        if (card) {
          card.style.backgroundImage = `url(${ev.target.result})`;
          card.style.backgroundSize = 'cover';
          card.style.backgroundPosition = 'center';
          card.style.backgroundRepeat = 'no-repeat';
          window.DocFlow.Editor?.notifyChange();
          showToast('Slide background image applied from device', 'success');
        }
        updateLayoutSetting('bgImage', ev.target.result);
      };
      reader.readAsDataURL(file);
      e.target.value = '';
    });

    $('#pptBgOnlineUrlBtn')?.addEventListener('click', () => {
      $('#pptBgImagePopover')?.classList.remove('show');
      window.DocFlow.UI?.openModal?.('#pptOnlineBgModal');
      setTimeout(() => $('#pptOnlineBgUrlInput')?.focus(), 50);
    });

    $('#pptOnlineBgCloseBtn')?.addEventListener('click', () => window.DocFlow.UI?.closeModal?.('#pptOnlineBgModal'));
    $('#pptOnlineBgCancelBtn')?.addEventListener('click', () => window.DocFlow.UI?.closeModal?.('#pptOnlineBgModal'));

    $('#pptOnlineBgApplyBtn')?.addEventListener('click', () => {
      if (!requirePptxExtensionAction()) {
        window.DocFlow.UI?.closeModal?.('#pptOnlineBgModal');
        return;
      }
      const url = ($('#pptOnlineBgUrlInput')?.value || '').trim();
      if (url) {
        const slides = document.querySelectorAll('#editor .pptx-slide-wrapper');
        const curSlide = slides[currentActiveSlideIndex] || document.querySelector('#editor .pptx-slide-wrapper');
        const card = curSlide ? (curSlide.querySelector('.pptx-slide-card') || curSlide) : null;
        if (card) {
          card.style.backgroundImage = `url(${url})`;
          card.style.backgroundSize = 'cover';
          card.style.backgroundPosition = 'center';
          card.style.backgroundRepeat = 'no-repeat';
          window.DocFlow.Editor?.notifyChange();
          showToast('Online slide background image applied', 'success');
        }
        updateLayoutSetting('bgImage', url);
        window.DocFlow.UI?.closeModal?.('#pptOnlineBgModal');
      } else {
        showToast('Please enter an image URL', 'warning');
      }
    });

    $('#pptBgRemoveBtn')?.addEventListener('click', () => {
      $('#pptBgImagePopover')?.classList.remove('show');
      if (!requirePptxExtensionAction()) return;
      const slides = document.querySelectorAll('#editor .pptx-slide-wrapper');
      const curSlide = slides[currentActiveSlideIndex] || document.querySelector('#editor .pptx-slide-wrapper');
      const card = curSlide ? (curSlide.querySelector('.pptx-slide-card') || curSlide) : null;
      if (card) {
        card.style.backgroundImage = 'none';
        window.DocFlow.Editor?.notifyChange();
        showToast('Slide background image removed', 'info');
      }
      updateLayoutSetting('bgImage', null);
      $('#pptBgImagePopover')?.classList.remove('show');
    });

    // Auto-Fit Text to Slide Boundaries (Issue 1)
    $('#pptAutoFitBtn')?.addEventListener('click', () => {
      if (!requirePptxExtensionAction()) return;
      const slides = document.querySelectorAll('#editor .pptx-slide-wrapper');
      const curSlide = slides[currentActiveSlideIndex] || document.querySelector('#editor .pptx-slide-wrapper');
      const card = curSlide ? (curSlide.querySelector('.pptx-slide-card') || curSlide) : null;
      if (card) {
        autoFitSlideText(card, true);
      } else {
        showToast('Select a presentation slide first', 'info');
      }
    });

    // Slide Size (16:9 Widescreen 13.333x7.5 in vs Standard 4:3 10x7.5 in)
    $('#pptSlideSizeBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      if (!requirePptxExtensionAction()) return;
      const pop = $('#pptSlideSizePopover');
      const btn = $('#pptSlideSizeBtn');
      if (pop?.classList.contains('show')) pop.classList.remove('show');
      else if (pop && btn) window.DocFlow.UI.positionPopover(btn, pop);
    });
    $$('#pptSlideSizePopover .spacing-opt-item[data-ppt-ratio]').forEach(item => {
      item.addEventListener('click', e => {
        e.stopPropagation();
        const ratio = item.dataset.pptRatio === '4:3' ? '4:3' : '16:9';
        applyPptSlideSize(ratio, true);
        $('#pptSlideSizePopover')?.classList.remove('show');
        window.DocFlow.Editor?.notifyChange?.();
      });
    });

    // Speaker Notes Toggle
    $('#pptNotesBtn')?.addEventListener('click', () => {
      if (!requirePptxExtensionAction()) return;
      const slides = document.querySelectorAll('#editor .pptx-slide-wrapper');
      const curSlide = slides[currentActiveSlideIndex] || document.querySelector('#editor .pptx-slide-wrapper');
      if (!curSlide) return;
      let notes = curSlide.querySelector('.slide-speaker-notes');
      if (notes) {
        notes.remove();
        $('#pptNotesBtn')?.classList.remove('active');
        showToast('Speaker notes closed', 'info');
      } else {
        curSlide.insertAdjacentHTML('beforeend', `
          <div class="slide-speaker-notes">
            <div class="slide-speaker-notes-title"><i class="fas fa-comment-dots"></i> Speaker Notes</div>
            <div class="slide-speaker-notes-content" contenteditable="true">Click here to add presentation notes...</div>
          </div>
        `);
        $('#pptNotesBtn')?.classList.add('active');
        showToast('Speaker notes opened', 'success');
      }
      window.DocFlow.Editor?.notifyChange();
    });

    // Slide Transitions (Issue 3 & issue2: Expanded transitions & animations)
    $('#pptTransitionBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      if (!requirePptxExtensionAction()) return;
      const pop = $('#pptTransitionPopover');
      const btn = $('#pptTransitionBtn');
      if (pop?.classList.contains('show')) pop.classList.remove('show');
      else if (pop && btn) window.DocFlow.UI.positionPopover(btn, pop);
    });

    $$('#pptTransitionPopover .spacing-opt-item[data-transition]').forEach(item => {
      item.addEventListener('click', () => {
        const trans = item.dataset.transition;
        const slides = document.querySelectorAll('#editor .pptx-slide-wrapper');
        const curSlide = slides[currentActiveSlideIndex] || document.querySelector('#editor .pptx-slide-wrapper');
        if (curSlide) {
          curSlide.dataset.transition = trans;
          const card = curSlide.querySelector('.pptx-slide-card') || curSlide;
          card.className = card.className.replace(/\banim-ppt-[\w-]+\b/g, '').trim();
          if (trans && trans !== 'none') {
            card.style.setProperty('--ppt-trans-dur', (currentPptTransitionDuration || '1.0') + 's');
            void card.offsetWidth;
            card.classList.add(`anim-ppt-${trans}`);
          }
        }
        $$('#pptTransitionPopover .spacing-opt-item').forEach(el => el.classList.remove('active'));
        item.classList.add('active');
        showToast(`Slide transition applied: ${trans}`, 'success');
        $('#pptTransitionPopover')?.classList.remove('show');
      });
    });

    // Slide Element Animations (Problem 2)
    $('#pptAnimationBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      if (!requirePptxExtensionAction()) return;
      const pop = $('#pptAnimationPopover');
      const btn = $('#pptAnimationBtn');
      if (pop?.classList.contains('show')) pop.classList.remove('show');
      else if (pop && btn) window.DocFlow.UI.positionPopover(btn, pop);
    });

    $$('#pptAnimationPopover .spacing-opt-item[data-animation]').forEach(item => {
      item.addEventListener('click', () => {
        const anim = item.dataset.animation;
        const sel = window.getSelection();
        let targetEl = null;
        if (sel && sel.rangeCount && !sel.isCollapsed) {
          let node = sel.getRangeAt(0).commonAncestorContainer;
          if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;
          targetEl = node.closest('.pptx-slide-title, .pptx-slide-body, .slide-title-box, .slide-content-box, .slide-nested-card, .docflow-shape-wrapper, p, h1, h2, h3, div');
        }
        if (!targetEl) {
          const slides = document.querySelectorAll('#editor .pptx-slide-wrapper');
          const curSlide = slides[currentActiveSlideIndex] || document.querySelector('#editor .pptx-slide-wrapper');
          targetEl = curSlide?.querySelector('.pptx-slide-title') || curSlide?.querySelector('.pptx-slide-card') || curSlide;
        }

        if (targetEl) {
          targetEl.className = targetEl.className.replace(/\banim-[\w-]+\b/g, '').trim();
          if (anim && anim !== 'none') {
            targetEl.style.setProperty('--ppt-anim-dur', (currentPptAnimDuration || '1.0') + 's');
            void targetEl.offsetWidth;
            targetEl.classList.add(`anim-${anim}`);
            targetEl.dataset.animation = anim;
          } else {
            delete targetEl.dataset.animation;
          }
          window.DocFlow.Editor?.notifyChange();
          showToast(`Animation applied: ${anim}`, 'success');
        } else {
          showToast('Select an element or slide to apply animation', 'info');
        }

        $$('#pptAnimationPopover .spacing-opt-item').forEach(el => el.classList.remove('active'));
        item.classList.add('active');
        $('#pptAnimationPopover')?.classList.remove('show');
      });
    });

    // Move Slides & Presentation Slide Show
    $('#pptMoveUpBtn')?.addEventListener('click', () => {
      if (!requirePptxExtensionAction()) return;
      movePptSlide(-1);
    });
    $('#pptMoveDownBtn')?.addEventListener('click', () => {
      if (!requirePptxExtensionAction()) return;
      movePptSlide(1);
    });
    // Slide Show Dropdown & Controls (Item 2)
    const getPptShowPopover = () => $('#pptStartSlideShowPopover') || $('#pptStartSlideShowMenu');
    $('#pptStartSlideShowBtn')?.addEventListener('click', (e) => {
      e.stopPropagation();
      if (!requirePptxExtensionAction()) return;
      const pop = getPptShowPopover();
      const btn = $('#pptStartSlideShowBtn');
      if (pop) {
        if (pop.classList.contains('show')) {
          pop.classList.remove('show');
        } else if (btn && window.DocFlow.UI?.positionPopover) {
          window.DocFlow.UI.positionPopover(btn, pop);
        } else {
          pop.classList.add('show');
        }
      }
    });
    $('#pptPlayFromBeginningBtn')?.addEventListener('click', (e) => {
      e.stopPropagation();
      getPptShowPopover()?.classList.remove('show');
      startSlideShow(false);
    });
    $('#pptPlayFromCurrentBtn')?.addEventListener('click', (e) => {
      e.stopPropagation();
      getPptShowPopover()?.classList.remove('show');
      startSlideShow(true);
    });
    document.addEventListener('click', (e) => {
      if (!e.target.closest('#pptStartSlideShowDropdownWrap')) {
        getPptShowPopover()?.classList.remove('show');
      }
    });

    // PPT Slide Image Insertion (Problem 2)
    $('#pptInsertImageBtn')?.addEventListener('click', () => {
      if (!requirePptxExtensionAction()) return;
      $('#pptImageFileInput')?.click();
    });
    $('#pptImageFileInput')?.addEventListener('change', e => {
      if (!requirePptxExtensionAction()) {
        e.target.value = '';
        return;
      }
      const file = e.target.files?.[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = ev => {
        const dataUrl = ev.target.result;
        const slides = Array.from(document.querySelectorAll('#editor .pptx-slide-wrapper'));
        const curSlide = slides[currentActiveSlideIndex] || document.querySelector('#editor .pptx-slide-wrapper');
        if (curSlide) {
          const card = curSlide.querySelector('.pptx-slide-card') || curSlide;
          const img = document.createElement('img');
          img.src = dataUrl;
          img.alt = file.name;
          img.className = 'ppt-slide-embedded-img';
          const defaultImgW = Math.min(280, Math.max(140, Math.round((card.clientWidth || 720) * 0.42)));
          img.style.width = defaultImgW + 'px';
          img.style.maxWidth = '85%';
          img.style.maxHeight = '260px';
          img.style.height = 'auto';
          img.style.borderRadius = '6px';
          img.style.display = 'block';
          img.style.margin = '0';
          img.style.cursor = 'move';
          placePptSlideElement(card, img, { defaultW: defaultImgW, defaultH: 180 });
          window.DocFlow.ImageManager?.attachImageListeners?.(img);
          window.DocFlow.ImageManager?.selectImage?.(img);
          window.DocFlow.Editor?.notifyChange?.();
          showToast('Image inserted onto slide! Drag or use handles to resize & arrange freely.', 'success');
        } else {
          showToast('Select a slide first to insert image', 'warning');
        }
      };
      reader.readAsDataURL(file);
      e.target.value = '';
    });

    // PPT Duration / Timer Dropdown (Problem 2: Separate Transition & Animation Timers)
    function updatePptDurationBtnLabel() {
      const btnSpan = $('#pptDurationBtn span');
      if (btnSpan) btnSpan.textContent = `Timers: T ${currentPptTransitionDuration}s | A ${currentPptAnimDuration}s`;
    }

    $('#pptDurationBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      if (!requirePptxExtensionAction()) return;
      const pop = $('#pptDurationPopover');
      const btn = $('#pptDurationBtn');
      if (pop?.classList.contains('show')) pop.classList.remove('show');
      else if (pop && btn) window.DocFlow.UI.positionPopover(btn, pop);
    });

    // Transition Timer (How long slide transition takes to show)
    $$('#pptDurationPopover .spacing-opt-item[data-trans-timer]').forEach(item => {
      item.addEventListener('click', () => {
        currentPptTransitionDuration = item.dataset.transTimer;
        $$('#pptDurationPopover .spacing-opt-item[data-trans-timer]').forEach(el => el.classList.remove('active'));
        item.classList.add('active');
        document.documentElement.style.setProperty('--ppt-trans-dur', currentPptTransitionDuration + 's');
        const slides = document.querySelectorAll('#editor .pptx-slide-wrapper');
        const curSlide = slides[currentActiveSlideIndex] || document.querySelector('#editor .pptx-slide-wrapper');
        if (curSlide) curSlide.style.setProperty('--ppt-trans-dur', currentPptTransitionDuration + 's');
        updatePptDurationBtnLabel();
        showToast(`Transition timer: ${currentPptTransitionDuration}s`, 'info');
        $('#pptDurationPopover')?.classList.remove('show');
      });
    });

    // Animation Timer (How long element animation takes to show)
    $$('#pptDurationPopover .spacing-opt-item[data-anim-timer]').forEach(item => {
      item.addEventListener('click', () => {
        currentPptAnimDuration = item.dataset.animTimer;
        $$('#pptDurationPopover .spacing-opt-item[data-anim-timer]').forEach(el => el.classList.remove('active'));
        item.classList.add('active');
        document.documentElement.style.setProperty('--ppt-anim-dur', currentPptAnimDuration + 's');
        const slides = document.querySelectorAll('#editor .pptx-slide-wrapper');
        const curSlide = slides[currentActiveSlideIndex] || document.querySelector('#editor .pptx-slide-wrapper');
        if (curSlide) curSlide.style.setProperty('--ppt-anim-dur', currentPptAnimDuration + 's');
        updatePptDurationBtnLabel();
        showToast(`Animation timer: ${currentPptAnimDuration}s`, 'info');
        $('#pptDurationPopover')?.classList.remove('show');
      });
    });

    // Backward compatibility for data-duration
    $$('#pptDurationPopover .spacing-opt-item[data-duration]').forEach(item => {
      item.addEventListener('click', () => {
        currentPptTransitionDuration = item.dataset.duration;
        $$('#pptDurationPopover .spacing-opt-item[data-duration]').forEach(el => el.classList.remove('active'));
        item.classList.add('active');
        document.documentElement.style.setProperty('--ppt-trans-dur', currentPptTransitionDuration + 's');
        updatePptDurationBtnLabel();
        showToast(`Slide transition speed: ${currentPptTransitionDuration}s`, 'info');
        $('#pptDurationPopover')?.classList.remove('show');
      });
    });

    // AutoAdvance timer for presentation slide show
    $$('#pptDurationPopover .spacing-opt-item[data-advance]').forEach(item => {
      item.addEventListener('click', () => {
        currentPptAutoAdvance = parseInt(item.dataset.advance, 10);
        $$('#pptDurationPopover .spacing-opt-item[data-advance]').forEach(el => el.classList.remove('active'));
        item.classList.add('active');
        showToast(currentPptAutoAdvance > 0 ? `SlideShow AutoPlay: ${currentPptAutoAdvance}s per slide` : 'SlideShow AutoPlay: Manual', 'info');
        $('#pptDurationPopover')?.classList.remove('show');
      });
    });

    // 8. Dedicated Excel Ribbon Panel Controls (Issue 5)
    $('#excelMergeCellsBtn')?.addEventListener('click', () => {
      handleExcelTableAction('merge');
    });
    $('#excelUnmergeCellsBtn')?.addEventListener('click', () => {
      handleExcelTableAction('unmerge');
    });
    $('#excelAddRowAboveBtn')?.addEventListener('click', () => {
      handleExcelTableAction('add-row-above');
    });
    $('#excelAddRowBelowBtn')?.addEventListener('click', () => {
      handleExcelTableAction('add-row-below');
    });
    $('#excelDelRowBtn')?.addEventListener('click', () => {
      handleExcelTableAction('delete-row');
    });
    $('#excelAddColLeftBtn')?.addEventListener('click', () => {
      handleExcelTableAction('add-col-left');
    });
    $('#excelAddColRightBtn')?.addEventListener('click', () => {
      handleExcelTableAction('add-col-right');
    });
    $('#excelDelColBtn')?.addEventListener('click', () => {
      handleExcelTableAction('delete-col');
    });

    $('#excelFunctionBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      const pop = $('#excelFunctionPopover') || $('#excelFormulaPopover');
      const btn = $('#excelFunctionBtn');
      if (pop?.classList.contains('show')) pop.classList.remove('show');
      else if (pop && btn) window.DocFlow.UI.positionPopover(btn, pop);
    });
    $('#excelFormulaBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      applyExcelFormula('SUM');
    });
    $$('#excelFunctionPopover .spacing-opt-item[data-formula], #excelFormulaPopover .spacing-opt-item[data-formula]').forEach(item => {
      item.addEventListener('click', () => {
        applyExcelFormula(item.dataset.formula);
        $('#excelFunctionPopover')?.classList.remove('show');
        $('#excelFormulaPopover')?.classList.remove('show');
      });
    });

    function getExcelTargetCells() {
      if (!isExcelExtensionDoc()) return [];
      const table = document.querySelector('.excel-grid-table');
      if (!table) return [];
      const selected = Array.from(table.querySelectorAll('td.excel-cell-selected'));
      if (selected.length > 0) return selected;
      const cell = getActiveTableCell();
      return cell ? [cell] : [];
    }

    $('#excelFmtCurrencyBtn')?.addEventListener('click', () => {
      if (!requireExcelExtensionAction()) return;
      const cells = getExcelTargetCells();
      if (!cells.length) {
        showToast('Click inside a spreadsheet cell first', 'info');
        return;
      }
      window.DocFlow.Editor?.saveSnapshot?.(true);
      cells.forEach(cell => {
        const num = parseFloat(cell.textContent.replace(/[^0-9.-]/g, '')) || 0;
        cell.textContent = `$${num.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
      });
      const formulaInput = document.querySelector('.excel-formula-input');
      if (formulaInput && window._activeExcelCell) formulaInput.value = window._activeExcelCell.textContent || '';
      window.DocFlow.Editor?.notifyChange();
      showToast(`Formatted ${cells.length} cell(s) as Currency ($)`, 'info');
      restoreCellFocus(cells[0]);
    });

    $('#excelFmtPercentBtn')?.addEventListener('click', () => {
      if (!requireExcelExtensionAction()) return;
      const cells = getExcelTargetCells();
      if (!cells.length) {
        showToast('Click inside a spreadsheet cell first', 'info');
        return;
      }
      window.DocFlow.Editor?.saveSnapshot?.(true);
      cells.forEach(cell => {
        const num = parseFloat(cell.textContent.replace(/[^0-9.-]/g, '')) || 0;
        cell.textContent = `${(num * (num < 1 ? 100 : 1)).toFixed(1)}%`;
      });
      const formulaInput = document.querySelector('.excel-formula-input');
      if (formulaInput && window._activeExcelCell) formulaInput.value = window._activeExcelCell.textContent || '';
      window.DocFlow.Editor?.notifyChange();
      showToast(`Formatted ${cells.length} cell(s) as Percentage (%)`, 'info');
      restoreCellFocus(cells[0]);
    });

    $('#excelFmtDecimalIncBtn')?.addEventListener('click', () => {
      if (!requireExcelExtensionAction()) return;
      const cells = getExcelTargetCells();
      if (!cells.length) {
        showToast('Click inside a spreadsheet cell first', 'info');
        return;
      }
      window.DocFlow.Editor?.saveSnapshot?.(true);
      cells.forEach(cell => {
        const text = (cell.textContent || '').trim();
        const num = parseFloat(text.replace(/[^0-9.-]/g, '')) || 0;
        const decMatch = text.match(/\.(\d+)/);
        const curDec = decMatch ? decMatch[1].length : 0;
        const newDec = Math.min(6, curDec + 1);
        cell.textContent = num.toFixed(newDec);
      });
      const formulaInput = document.querySelector('.excel-formula-input');
      if (formulaInput && window._activeExcelCell) formulaInput.value = window._activeExcelCell.textContent || '';
      window.DocFlow.Editor?.notifyChange();
      showToast(`Increased decimals on ${cells.length} cell(s)`, 'info');
      restoreCellFocus(cells[0]);
    });

    $('#excelFmtDecimalDecBtn')?.addEventListener('click', () => {
      if (!requireExcelExtensionAction()) return;
      const cells = getExcelTargetCells();
      if (!cells.length) {
        showToast('Click inside a spreadsheet cell first', 'info');
        return;
      }
      window.DocFlow.Editor?.saveSnapshot?.(true);
      cells.forEach(cell => {
        const text = (cell.textContent || '').trim();
        const num = parseFloat(text.replace(/[^0-9.-]/g, '')) || 0;
        const decMatch = text.match(/\.(\d+)/);
        const curDec = decMatch ? decMatch[1].length : 0;
        const newDec = Math.max(0, curDec - 1);
        cell.textContent = newDec === 0 ? Math.round(num).toString() : num.toFixed(newDec);
      });
      const formulaInput = document.querySelector('.excel-formula-input');
      if (formulaInput && window._activeExcelCell) formulaInput.value = window._activeExcelCell.textContent || '';
      window.DocFlow.Editor?.notifyChange();
      showToast(`Decreased decimals on ${cells.length} cell(s)`, 'info');
      restoreCellFocus(cells[0]);
    });

    $('#excelBorderBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      if (!requireExcelExtensionAction()) return;
      const pop = $('#excelBorderPopover');
      const btn = $('#excelBorderBtn');
      if (pop?.classList.contains('show')) pop.classList.remove('show');
      else if (pop && btn) window.DocFlow.UI.positionPopover(btn, pop);
    });
    $$('#excelBorderPopover .spacing-opt-item[data-border]').forEach(item => {
      item.addEventListener('click', () => {
        if (!requireExcelExtensionAction()) {
          $('#excelBorderPopover')?.classList.remove('show');
          return;
        }
        const type = item.dataset.border;
        if (type === 'custom') {
          $('#excelBorderPopover')?.classList.remove('show');
          openModal('#excelCustomBorderModal');
          return;
        }

        const cell = getActiveTableCell();
        const table = cell ? cell.closest('.excel-grid-table, table') : document.querySelector('.excel-grid-table');
        if (table) {
          window.DocFlow.Editor?.saveSnapshot?.();
          const selected = Array.from(table.querySelectorAll('td.excel-cell-selected'));
          const targets = selected.length > 0 ? selected : (cell ? [cell] : Array.from(table.querySelectorAll('td')));
          const defaultBorderColor = '#0f172a';

          if (type === 'outside') {
            const minR = Math.min(...targets.map(c => c.closest('tr').rowIndex));
            const maxR = Math.max(...targets.map(c => c.closest('tr').rowIndex));
            const minC = Math.min(...targets.map(c => c.cellIndex));
            const maxC = Math.max(...targets.map(c => c.cellIndex));
            targets.forEach(c => {
              c.classList.add('excel-border-applied');
              const rIdx = c.closest('tr').rowIndex;
              const cIdx = c.cellIndex;
              if (rIdx === minR) c.style.setProperty('border-top', `2px solid ${defaultBorderColor}`, 'important');
              if (rIdx === maxR) c.style.setProperty('border-bottom', `2px solid ${defaultBorderColor}`, 'important');
              if (cIdx === minC) c.style.setProperty('border-left', `2px solid ${defaultBorderColor}`, 'important');
              if (cIdx === maxC) c.style.setProperty('border-right', `2px solid ${defaultBorderColor}`, 'important');
            });
          } else {
            targets.forEach(c => {
              if (type === 'all') {
                c.classList.add('excel-border-applied');
                c.style.setProperty('border', `1.5px solid ${defaultBorderColor}`, 'important');
              } else if (type === 'thick-bottom') {
                c.classList.add('excel-border-applied');
                c.style.setProperty('border-bottom', `3px solid ${defaultBorderColor}`, 'important');
              } else if (type === 'top-bottom') {
                c.classList.add('excel-border-applied');
                c.style.setProperty('border-top', `1.5px solid ${defaultBorderColor}`, 'important');
                c.style.setProperty('border-bottom', `3px double ${defaultBorderColor}`, 'important');
              } else if (type === 'left') {
                c.classList.add('excel-border-applied');
                c.style.setProperty('border-left', `2px solid ${defaultBorderColor}`, 'important');
              } else if (type === 'right') {
                c.classList.add('excel-border-applied');
                c.style.setProperty('border-right', `2px solid ${defaultBorderColor}`, 'important');
              } else if (type === 'top') {
                c.classList.add('excel-border-applied');
                c.style.setProperty('border-top', `2px solid ${defaultBorderColor}`, 'important');
              } else if (type === 'bottom') {
                c.classList.add('excel-border-applied');
                c.style.setProperty('border-bottom', `2px solid ${defaultBorderColor}`, 'important');
              } else if (type === 'none') {
                c.classList.remove('excel-border-applied');
                c.style.removeProperty('border');
                c.style.removeProperty('border-top');
                c.style.removeProperty('border-bottom');
                c.style.removeProperty('border-left');
                c.style.removeProperty('border-right');
              }
            });
          }
          window.DocFlow.Editor?.notifyChange();
          showToast(`Border style applied: ${type}`, 'info');
        }
        $('#excelBorderPopover')?.classList.remove('show');
        restoreCellFocus(cell);
      });
    });

    // Excel Custom Border Dialog Wiring (Issue 4)
    $('#excelCustomBorderBtn')?.addEventListener('click', () => {
      $('#excelBorderPopover')?.classList.remove('show');
      openModal('#excelCustomBorderModal');
    });

    $('#excelBorderColorInput')?.addEventListener('input', e => {
      const hex = $('#excelBorderColorHex');
      if (hex) hex.textContent = e.target.value;
    });

    $('#excelCustomBorderCloseBtn')?.addEventListener('click', () => {
      closeModal('#excelCustomBorderModal');
    });
    $('#excelCustomBorderCancelBtn')?.addEventListener('click', () => {
      closeModal('#excelCustomBorderModal');
    });

    $('#excelCustomBorderApplyBtn')?.addEventListener('click', () => {
      if (!requireExcelExtensionAction()) {
        closeModal('#excelCustomBorderModal');
        return;
      }
      const width = $('#excelBorderWidthInput')?.value || '1px';
      const style = $('#excelBorderStyleInput')?.value || 'solid';
      const color = $('#excelBorderColorInput')?.value || '#16a34a';
      const sides = $('#excelBorderSidesInput')?.value || 'all';

      const cell = getActiveTableCell();
      const table = cell ? cell.closest('.excel-grid-table, table') : document.querySelector('.excel-grid-table');
      if (!table) {
        showToast('Please click inside an Excel spreadsheet first', 'warning');
        closeModal('#excelCustomBorderModal');
        return;
      }

      window.DocFlow.Editor?.saveSnapshot?.();
      const selected = Array.from(table.querySelectorAll('td.excel-cell-selected'));
      const targets = selected.length > 0 ? selected : (cell ? [cell] : Array.from(table.querySelectorAll('td')));
      const borderRule = `${width} ${style} ${color}`;

      if (sides === 'outline') {
        const minR = Math.min(...targets.map(c => c.closest('tr').rowIndex));
        const maxR = Math.max(...targets.map(c => c.closest('tr').rowIndex));
        const minC = Math.min(...targets.map(c => c.cellIndex));
        const maxC = Math.max(...targets.map(c => c.cellIndex));

        targets.forEach(c => {
          c.classList.add('excel-border-applied');
          const rIdx = c.closest('tr').rowIndex;
          const cIdx = c.cellIndex;
          if (rIdx === minR) c.style.setProperty('border-top', borderRule, 'important');
          if (rIdx === maxR) c.style.setProperty('border-bottom', borderRule, 'important');
          if (cIdx === minC) c.style.setProperty('border-left', borderRule, 'important');
          if (cIdx === maxC) c.style.setProperty('border-right', borderRule, 'important');
        });
      } else {
        targets.forEach(c => {
          c.classList.add('excel-border-applied');
          if (sides === 'all') {
            c.style.setProperty('border', borderRule, 'important');
          } else if (sides === 'top') {
            c.style.setProperty('border-top', borderRule, 'important');
          } else if (sides === 'bottom') {
            c.style.setProperty('border-bottom', borderRule, 'important');
          } else if (sides === 'left') {
            c.style.setProperty('border-left', borderRule, 'important');
          } else if (sides === 'right') {
            c.style.setProperty('border-right', borderRule, 'important');
          } else if (sides === 'top-bottom') {
            c.style.setProperty('border-top', borderRule, 'important');
            c.style.setProperty('border-bottom', borderRule, 'important');
          }
        });
      }

      window.DocFlow.Editor?.notifyChange();
      showToast(`Custom border applied: ${width} ${style} ${sides}`, 'success');
      closeModal('#excelCustomBorderModal');
      restoreCellFocus(cell);
    });

    $('#excelCellFillBtn')?.addEventListener('click', () => {
      if (!requireExcelExtensionAction()) return;
      $('#excelCellFillInput')?.click();
    });

    $('#excelCellFillInput')?.addEventListener('input', e => {
      if (!isExcelExtensionDoc()) return;
      const cell = getActiveTableCell();
      const table = cell ? cell.closest('.excel-grid-table, table') : document.querySelector('.excel-grid-table');
      if (table) {
        const selected = Array.from(table.querySelectorAll('td.excel-cell-selected'));
        const targets = selected.length > 0 ? selected : (cell ? [cell] : []);
        targets.forEach(c => {
          c.dataset.customFill = 'true';
          c.style.setProperty('background-color', e.target.value, 'important');
        });
        window.DocFlow.Editor?.notifyChange();
        showToast('Cell fill color applied', 'success');
      } else {
        showToast('Click inside a spreadsheet cell first to apply fill', 'info');
      }
      restoreCellFocus(cell);
    });

    $('#excelSortAscBtn')?.addEventListener('mousedown', e => e.preventDefault());
    $('#excelSortAscBtn')?.addEventListener('click', () => {
      if (!requireExcelExtensionAction()) return;
      window.DocFlow.Editor?.sortSelectedTextOrTable('asc');
      restoreCellFocus(getActiveTableCell());
    });

    $('#excelSortDescBtn')?.addEventListener('mousedown', e => e.preventDefault());
    $('#excelSortDescBtn')?.addEventListener('click', () => {
      if (!requireExcelExtensionAction()) return;
      window.DocFlow.Editor?.sortSelectedTextOrTable('desc');
      restoreCellFocus(getActiveTableCell());
    });
    // Excel Filter Dropdown & Functionality (Issue 3: Condition-Based Filtering)
    const populateExcelFilterColumns = () => {
      const colSelect = $('#excelFilterColumnSelect');
      if (!colSelect) return;
      const table = document.querySelector('.excel-grid-table') || document.querySelector('#editor table');
      const curVal = colSelect.value;
      colSelect.innerHTML = '<option value="all">Entire Sheet (All Columns)</option>';
      if (!table) return;

      const theadThs = Array.from(table.querySelectorAll('thead th.excel-col-hdr'));
      const firstRowTds = Array.from(table.querySelectorAll('tbody tr:first-child td'));

      theadThs.forEach((th, idx) => {
        const colLetter = th.textContent.trim() || `Col ${idx + 1}`;
        const headerName = firstRowTds[idx]?.textContent.trim();
        const label = headerName ? `${colLetter} — "${headerName.substring(0, 16)}"` : `Column ${colLetter}`;
        const opt = document.createElement('option');
        opt.value = String(idx + 1);
        opt.textContent = label;
        colSelect.appendChild(opt);
      });

      const activeCell = window._activeExcelCell || table.querySelector('td.excel-cell-selected');
      if (activeCell && activeCell.cellIndex > 0) {
        colSelect.value = String(activeCell.cellIndex);
      } else if (curVal && colSelect.querySelector(`option[value="${curVal}"]`)) {
        colSelect.value = curVal;
      }
    };

    $('#excelFilterBtn')?.addEventListener('click', (e) => {
      e.stopPropagation();
      const pop = $('#excelFilterPopover');
      const btn = $('#excelFilterBtn');
      if (pop && btn) {
        if (pop.classList.contains('show')) {
          pop.classList.remove('show');
        } else {
          populateExcelFilterColumns();
          window.DocFlow.UI?.positionPopover?.(btn, pop);
        }
      }
    });

    $('#excelFilterConditionSelect')?.addEventListener('change', e => {
      const valGroup = $('#excelFilterValGroup');
      const cond = e.target.value;
      if (valGroup) {
        valGroup.style.display = (cond === 'is_empty' || cond === 'is_not_empty') ? 'none' : 'block';
      }
    });

    function testCellFilterCondition(cellRawText, cond, query, isCase) {
      let val = (cellRawText || '').trim();
      let target = (query || '').trim();
      if (!isCase) {
        val = val.toLowerCase();
        target = target.toLowerCase();
      }
      const numVal = parseFloat(val.replace(/[^0-9.-]/g, ''));
      const numTarget = parseFloat(target.replace(/[^0-9.-]/g, ''));
      const hasNumbers = !isNaN(numVal) && !isNaN(numTarget) && val.length > 0 && target.length > 0;

      switch (cond) {
        case 'contains':
          return val.includes(target);
        case 'not_contains':
          return !val.includes(target);
        case 'equals':
          return hasNumbers ? numVal === numTarget : val === target;
        case 'not_equals':
          return hasNumbers ? numVal !== numTarget : val !== target;
        case 'starts_with':
          return val.startsWith(target);
        case 'ends_with':
          return val.endsWith(target);
        case 'gt':
          return hasNumbers ? numVal > numTarget : val > target;
        case 'gte':
          return hasNumbers ? numVal >= numTarget : val >= target;
        case 'lt':
          return hasNumbers ? numVal < numTarget : val < target;
        case 'lte':
          return hasNumbers ? numVal <= numTarget : val <= target;
        case 'between': {
          const parts = target.split(/\.\.|\s+to\s+|,|-/).map(p => parseFloat(p.trim())).filter(n => !isNaN(n));
          if (parts.length >= 2 && !isNaN(numVal)) {
            const min = Math.min(parts[0], parts[1]);
            const max = Math.max(parts[0], parts[1]);
            return numVal >= min && numVal <= max;
          }
          return true;
        }
        case 'is_empty':
          return val.length === 0;
        case 'is_not_empty':
          return val.length > 0;
        default:
          return val.includes(target);
      }
    }

    const applyExcelFilter = () => {
      const table = document.querySelector('.excel-grid-table');
      if (!table) return;

      const colVal = $('#excelFilterColumnSelect')?.value || 'all';
      const cond = $('#excelFilterConditionSelect')?.value || 'contains';
      const q = ($('#excelFilterTextInput')?.value || '').trim();
      const isCase = $('#excelFilterCaseCheck')?.checked || false;

      const tbody = table.querySelector('tbody') || table;
      const rows = Array.from(tbody.querySelectorAll('tr'));
      let visibleCount = 0;

      rows.forEach(r => {
        const cells = Array.from(r.querySelectorAll('td'));
        let match = false;
        if (colVal === 'all') {
          if (cond === 'not_contains' || cond === 'not_equals') {
            match = cells.every(td => testCellFilterCondition(td.textContent, cond, q, isCase));
          } else if (cond === 'is_empty') {
            match = cells.every(td => (td.textContent || '').trim().length === 0);
          } else {
            match = cells.some(td => testCellFilterCondition(td.textContent, cond, q, isCase));
          }
        } else {
          const cIdx = parseInt(colVal, 10);
          const td = r.cells[cIdx];
          match = td ? testCellFilterCondition(td.textContent, cond, q, isCase) : false;
        }

        r.style.display = match ? '' : 'none';
        if (match) visibleCount++;
      });

      const badge = $('#excelFilterCountBadge');
      if (badge) {
        badge.textContent = `${visibleCount} of ${rows.length} rows visible`;
        badge.style.background = visibleCount < rows.length ? '#0284c7' : 'var(--bg-tertiary)';
        badge.style.color = visibleCount < rows.length ? '#ffffff' : 'var(--text-muted)';
      }
      updateExcelChartPositions(table.closest('.excel-spreadsheet-container'));
      showToast(`Filter applied: ${visibleCount} of ${rows.length} row(s) visible`, 'info');
    };

    $('#excelFilterApplyBtn')?.addEventListener('click', applyExcelFilter);
    $('#excelFilterTextInput')?.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') applyExcelFilter();
    });

    $('#excelFilterClearBtn')?.addEventListener('click', () => {
      const input = $('#excelFilterTextInput');
      if (input) input.value = '';
      const condSel = $('#excelFilterConditionSelect');
      if (condSel) condSel.value = 'contains';
      const caseCheck = $('#excelFilterCaseCheck');
      if (caseCheck) caseCheck.checked = false;
      const colSelect = $('#excelFilterColumnSelect');
      if (colSelect) colSelect.value = 'all';
      const valGroup = $('#excelFilterValGroup');
      if (valGroup) valGroup.style.display = 'block';

      const table = document.querySelector('.excel-grid-table');
      if (table) {
        table.querySelectorAll('tbody tr').forEach(r => r.style.display = '');
      }
      const badge = $('#excelFilterCountBadge');
      if (badge) {
        badge.textContent = 'All rows visible';
        badge.style.background = 'var(--bg-tertiary)';
        badge.style.color = 'var(--text-muted)';
      }
      $('#excelFilterPopover')?.classList.remove('show');
      updateExcelChartPositions(table?.closest('.excel-spreadsheet-container'));
      showToast('Spreadsheet filter cleared: All rows visible', 'success');
      restoreCellFocus(getActiveTableCell());
    });

    document.addEventListener('click', (e) => {
      if (!e.target.closest('#excelFilterDropdownWrap')) {
        $('#excelFilterPopover')?.classList.remove('show');
      }
    });

    // Equation / Calculation Bar in Top Right (Issue 1.5)
    const eqBar = $('#excelEquationBar');
    const toggleEquationBar = () => {
      if (!eqBar) return;
      const isVisible = eqBar.style.display === 'block';
      if (isVisible) {
        eqBar.style.display = 'none';
      } else {
        eqBar.style.display = 'block';
        const input = $('#excelEquationInput');
        if (input) {
          const activeCell = window._activeExcelCell;
          if (activeCell && activeCell.textContent.trim()) {
            input.value = activeCell.textContent.trim();
          }
          input.focus();
        }
      }
    };

    $('#excelEquationBtn')?.addEventListener('click', toggleEquationBar);
    $('#excelEquationCloseBtn')?.addEventListener('click', () => {
      if (eqBar) eqBar.style.display = 'none';
    });

    const solveEquation = () => {
      const input = $('#excelEquationInput');
      const resEl = $('#excelEquationResult');
      if (!input || !resEl) return null;
      let expr = (input.value || '').trim();
      if (!expr) {
        resEl.textContent = 'Result: 0';
        return 0;
      }

      if (expr.startsWith('=')) expr = expr.substring(1).trim();

      const table = document.querySelector('.excel-grid-table');

      // 1. Resolve spreadsheet cell ranges like A1:B3 into comma-separated numbers
      if (table) {
        expr = expr.replace(/\b([A-Z]+)(\d+):([A-Z]+)(\d+)\b/gi, (match, col1, row1, col2, row2) => {
          const getColIdx = (letters) => {
            let idx = 0;
            for (let i = 0; i < letters.length; i++) {
              idx = idx * 26 + (letters.charCodeAt(i) - 64);
            }
            return idx;
          };
          const c1 = getColIdx(col1.toUpperCase());
          const c2 = getColIdx(col2.toUpperCase());
          const r1 = parseInt(row1, 10);
          const r2 = parseInt(row2, 10);

          const minC = Math.min(c1, c2);
          const maxC = Math.max(c1, c2);
          const minR = Math.min(r1, r2);
          const maxR = Math.max(r1, r2);

          const vals = [];
          for (let r = minR; r <= maxR; r++) {
            const row = table.rows[r];
            if (row) {
              for (let c = minC; c <= maxC; c++) {
                if (row.cells[c]) {
                  const num = parseFloat((row.cells[c].textContent || '').replace(/[^0-9.-]/g, ''));
                  vals.push(isNaN(num) ? 0 : num);
                }
              }
            }
          }
          return vals.join(', ');
        });

        // 2. Resolve single cell references like A1, B2
        expr = expr.replace(/\b([A-Z]+)(\d+)\b/g, (match, colLetters, rowNum) => {
          let colIdx = 0;
          for (let i = 0; i < colLetters.length; i++) {
            colIdx = colIdx * 26 + (colLetters.charCodeAt(i) - 64);
          }
          const row = table.rows[parseInt(rowNum, 10)];
          if (row && row.cells[colIdx]) {
            const val = parseFloat((row.cells[colIdx].textContent || '').replace(/[^0-9.-]/g, ''));
            return isNaN(val) ? 0 : val;
          }
          return 0;
        });
      }

      // 3. Define mathematical environment & functions
      const mathScope = {
        SUM: (...args) => args.flat(Infinity).reduce((a, b) => Number(a) + Number(b), 0),
        AVG: (...args) => { const a = args.flat(Infinity); return a.length ? a.reduce((x, y) => Number(x) + Number(y), 0) / a.length : 0; },
        AVERAGE: (...args) => mathScope.AVG(...args),
        COUNT: (...args) => args.flat(Infinity).filter(x => !isNaN(parseFloat(x))).length,
        MAX: (...args) => Math.max(...args.flat(Infinity)),
        MIN: (...args) => Math.min(...args.flat(Infinity)),
        PRODUCT: (...args) => args.flat(Infinity).reduce((a, b) => Number(a) * Number(b), 1),
        ROUND: (x, d = 0) => { const m = Math.pow(10, d); return Math.round(Number(x) * m) / m; },
        SQRT: (x) => Math.sqrt(Number(x)),
        POW: (x, y) => Math.pow(Number(x), Number(y)),
        POWER: (x, y) => Math.pow(Number(x), Number(y)),
        LOG: (x) => Math.log10(Number(x)),
        LOG10: (x) => Math.log10(Number(x)),
        LN: (x) => Math.log(Number(x)),
        EXP: (x) => Math.exp(Number(x)),
        ABS: (x) => Math.abs(Number(x)),
        MOD: (x, y) => Number(x) % Number(y),
        SIN: (x) => {
          const rad = (Number(x) * Math.PI) / 180;
          return Math.abs(Math.sin(rad)) < 1e-12 ? 0 : (Math.abs(Math.sin(rad) - 1) < 1e-12 ? 1 : Number(Math.sin(rad).toFixed(6)));
        },
        COS: (x) => {
          const rad = (Number(x) * Math.PI) / 180;
          return Math.abs(Math.cos(rad)) < 1e-12 ? 0 : (Math.abs(Math.cos(rad) - 1) < 1e-12 ? 1 : Number(Math.cos(rad).toFixed(6)));
        },
        TAN: (x) => {
          const rad = (Number(x) * Math.PI) / 180;
          return Number(Math.tan(rad).toFixed(6));
        },
        PI: Math.PI,
        E: Math.E
      };

      let evalStr = expr.replace(/\^/g, '**');
      evalStr = evalStr.replace(/(\d+(?:\.\d+)?)\s*%(?!\s*\d)/g, '($1 * 0.01)');

      try {
        const scopeKeys = Object.keys(mathScope);
        const scopeVals = Object.values(mathScope);
        scopeKeys.forEach(k => {
          if (typeof mathScope[k] === 'function') {
            const lowerK = k.toLowerCase();
            if (!mathScope[lowerK]) {
              mathScope[lowerK] = mathScope[k];
              scopeKeys.push(lowerK);
              scopeVals.push(mathScope[k]);
            }
          }
        });
        mathScope['pi'] = Math.PI;
        scopeKeys.push('pi'); scopeVals.push(Math.PI);
        mathScope['e'] = Math.E;
        scopeKeys.push('e'); scopeVals.push(Math.E);

        const fn = new Function(...scopeKeys, `'use strict'; return (${evalStr});`);
        const val = fn(...scopeVals);

        let displayVal = '0';
        if (typeof val === 'number') {
          if (isNaN(val)) displayVal = 'NaN';
          else if (!isFinite(val)) displayVal = val > 0 ? 'Infinity' : '-Infinity';
          else displayVal = Number.isInteger(val) ? val.toString() : parseFloat(val.toFixed(6)).toString();
        } else if (val !== undefined && val !== null) {
          displayVal = String(val);
        }
        resEl.textContent = `Result: ${displayVal}`;
        return displayVal;
      } catch (err) {
        resEl.textContent = 'Syntax Error';
        return null;
      }
    };

    // Issue 4: Make equation pills clickable, evaluate immediately & display output
    $$('#excelEquationBar .eq-pill').forEach(pill => {
      pill.addEventListener('click', () => {
        const fnName = pill.dataset.fn || pill.textContent.trim();
        const input = $('#excelEquationInput');
        if (!input) return;

        const table = document.querySelector('.excel-grid-table');
        const selectedCells = table ? Array.from(table.querySelectorAll('td.excel-cell-selected')) : [];

        let insertedExpr = '';
        if (selectedCells.length > 1) {
          if (['SUM', 'AVERAGE', 'AVG', 'COUNT', 'MAX', 'MIN', 'PRODUCT'].includes(fnName.toUpperCase())) {
            const nums = selectedCells.map(c => parseFloat((c.textContent || '').replace(/[^0-9.-]/g, ''))).filter(n => !isNaN(n));
            insertedExpr = `${fnName}(${nums.length ? nums.join(', ') : '10, 20, 30'})`;
          } else {
            const firstVal = parseFloat((selectedCells[0].textContent || '').replace(/[^0-9.-]/g, '')) || 0;
            insertedExpr = fnName === 'PI' ? 'PI' : `${fnName}(${firstVal})`;
          }
        } else if (window._activeExcelCell && (window._activeExcelCell.textContent || '').trim().length > 0) {
          const cellVal = window._activeExcelCell.textContent.trim();
          const num = parseFloat(cellVal.replace(/[^0-9.-]/g, ''));
          const arg = !isNaN(num) ? num : cellVal;
          insertedExpr = fnName === 'PI' ? 'PI' : `${fnName}(${arg})`;
        } else if (input.value.trim().length > 0) {
          const curVal = input.value.trim().replace(/^=/, '');
          if (fnName === 'PI') {
            insertedExpr = `${curVal} * PI`;
          } else if (['POWER', 'POW', 'MOD', 'ROUND'].includes(fnName.toUpperCase()) && !curVal.includes(',')) {
            insertedExpr = `${fnName}(${curVal}, 2)`;
          } else {
            insertedExpr = `${fnName}(${curVal})`;
          }
        } else {
          if (fnName === 'PI') insertedExpr = 'PI';
          else if (['POWER', 'POW', 'MOD', 'ROUND'].includes(fnName.toUpperCase())) insertedExpr = `${fnName}(10, 2)`;
          else if (fnName === 'SQRT') insertedExpr = 'SQRT(16)';
          else if (['SIN', 'COS', 'TAN'].includes(fnName.toUpperCase())) insertedExpr = `${fnName}(90)`;
          else if (fnName === 'LOG') insertedExpr = 'LOG(100)';
          else if (fnName === 'LN') insertedExpr = 'LN(10)';
          else if (fnName === 'EXP') insertedExpr = 'EXP(1)';
          else insertedExpr = `${fnName}(10, 20, 30)`;
        }

        input.value = insertedExpr;
        input.focus();
        solveEquation();
      });
    });

    $('#excelEquationSolveBtn')?.addEventListener('click', solveEquation);
    $('#excelEquationInput')?.addEventListener('input', () => {
      solveEquation();
    });
    $('#excelEquationInput')?.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') solveEquation();
    });

    $('#excelEquationApplyBtn')?.addEventListener('click', () => {
      const val = solveEquation();
      if (val !== null && val !== 'Syntax Error') {
        const cell = window._activeExcelCell || document.querySelector('.excel-grid-table td.excel-cell-selected');
        if (cell && cell.tagName === 'TD') {
          window.DocFlow.Editor?.saveSnapshot?.(true);
          cell.textContent = val;
          const formulaInput = document.querySelector('.excel-formula-input');
          if (formulaInput) formulaInput.value = val;
          window.DocFlow.Editor?.notifyChange();
          window.DocFlow.Editor?.saveSnapshot?.(true);
          updateExcelChartPositions(cell.closest('.excel-spreadsheet-container'));
          showToast(`Inserted ${val} into active cell`, 'success');
          restoreCellFocus(cell);
        } else {
          showToast('Click a cell first to insert result', 'info');
        }
      }
    });

    $('#excelExportCsvBtn')?.addEventListener('click', () => {
      if (!requireExcelExtensionAction()) return;
      const table = document.querySelector('.excel-grid-table') || document.querySelector('#editor table');
      if (!table) {
        showToast('No table found to export as CSV', 'warning');
        return;
      }
      let csv = '';
      Array.from(table.rows).forEach(r => {
        const rowData = Array.from(r.cells).map(c => `"${c.textContent.replace(/"/g, '""').trim()}"`);
        csv += rowData.join(',') + '\r\n';
      });
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'spreadsheet_export.csv';
      a.click();
      URL.revokeObjectURL(url);
      showToast('Spreadsheet exported as CSV', 'success');
      restoreCellFocus(getActiveTableCell());
    });

    // 9. Dedicated PDF Ribbon Panel Controls
    $('#pdfRibbonPrevBtn')?.addEventListener('click', () => {
      if (!isPdfExtensionDoc()) {
        showToast('Open a PDF (.pdf) document first to navigate PDF pages', 'warning');
        return;
      }
      window.DocFlow.PDF?.prevPage?.();
    });
    $('#pdfRibbonNextBtn')?.addEventListener('click', () => {
      if (!isPdfExtensionDoc()) {
        showToast('Open a PDF (.pdf) document first to navigate PDF pages', 'warning');
        return;
      }
      window.DocFlow.PDF?.nextPage?.();
    });
    $('#pdfRibbonFirstPageBtn')?.addEventListener('click', () => {
      if (!isPdfExtensionDoc()) {
        showToast('Open a PDF (.pdf) document first to navigate PDF pages', 'warning');
        return;
      }
      window.DocFlow.PDF?.jumpToPage?.(1);
    });
    $('#pdfRibbonLastPageBtn')?.addEventListener('click', () => {
      if (!isPdfExtensionDoc()) {
        showToast('Open a PDF (.pdf) document first to navigate PDF pages', 'warning');
        return;
      }
      const total = window.DocFlow.PDF?.getTotalPages?.() || 1;
      window.DocFlow.PDF?.jumpToPage?.(total);
    });
    // PDF page jump is handled in pdf-viewer.js via inAppPromptModal

    $('#pdfCreateFromImagesBtn')?.addEventListener('click', () => {
      if (!isPdfExtensionDoc()) {
        showToast('Open a PDF (.pdf) document first to use PDF Tools', 'warning');
        return;
      }
      window.DocFlow.PDF?.openCreatePdfFromImagesModal?.();
    });
    $('#pdfRibbonExtractAllBtn')?.addEventListener('click', () => {
      if (!isPdfExtensionDoc()) {
        showToast('Open a PDF (.pdf) document first to extract content', 'warning');
        return;
      }
      window.DocFlow.PDF?.extractTextFromPdf?.(true);
    });
    $('#pdfRibbonMergeModalBtn')?.addEventListener('click', () => {
      if (!isPdfExtensionDoc()) {
        showToast('Open a PDF (.pdf) document first to use PDF Tools', 'warning');
        return;
      }
      window.DocFlow.PDF?.openMergeModal?.();
    });

    // 9. View Panel & Outline Actions
    $('#ribbonOutlineBtn')?.addEventListener('click', () => {
      window.DocFlow.Find?.toggleOutline();
    });
    $('#ribbonFindBtn')?.addEventListener('click', () => {
      window.DocFlow.Find?.openFindBar(false);
    });
    $('#ribbonHomeFindBtn')?.addEventListener('click', () => {
      window.DocFlow.Find?.openFindBar(false);
    });
    $('#ribbonReplaceBtn')?.addEventListener('click', () => {
      window.DocFlow.Find?.openFindBar(true);
    });
    $('#ribbonHomeReplaceBtn')?.addEventListener('click', () => {
      window.DocFlow.Find?.openFindBar(true);
    });

    // Presentation Slide Show Preview (Issue 1.b: advances exactly 1 slide per click)
    let isAdvancingSlideShow = false;
    $('#viewPresentationPreviewBtn')?.addEventListener('click', startSlideShow);
    $('#slideshowPrevBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      showSlideShowControls();
      if (isAdvancingSlideShow) return;
      isAdvancingSlideShow = true;
      showSlideShowIndex(currentSlideShowIdx - 1);
      setTimeout(() => { isAdvancingSlideShow = false; }, 220);
    });
    $('#slideshowNextBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      showSlideShowControls();
      if (isAdvancingSlideShow) return;
      isAdvancingSlideShow = true;
      showSlideShowIndex(currentSlideShowIdx + 1);
      setTimeout(() => { isAdvancingSlideShow = false; }, 220);
    });
    $('#slideshowExitBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      exitSlideShow();
    });
    $('#slideshowOverlay')?.addEventListener('click', e => {
      if (e.target.closest('.slideshow-controls')) return;
      if (document.activeElement && document.activeElement !== $('#slideshowOverlay') && typeof document.activeElement.blur === 'function') {
        try { document.activeElement.blur(); } catch (_) { }
      }
      showSlideShowControls();
    });

    // Reading Mode (Distraction-Free Reading - Document Editing Disabled: Item 4 + m.txt)
    function disableEditingInReadMode() {
      const ed = $('#editor');
      if (ed) {
        ed.contentEditable = 'false';
        ed.querySelectorAll('.pptx-slide-card, .slide-title-box, .slide-content-box, [data-slide], .slide-freeform-rect, .slide-nested-card, .doc-note-body, .doc-note-title, .doc-shape-text-editor, .onenote-checklist-text, .doc-header-editable, .doc-footer-editable, [contenteditable="true"]').forEach(el => {
          el.dataset.prevCe = el.getAttribute('contenteditable') || '';
          el.contentEditable = 'false';
        });
        ed.querySelectorAll('.excel-grid-table td').forEach(td => {
          td.contentEditable = 'false';
          if (!td.hasAttribute('tabindex')) td.setAttribute('tabindex', '-1');
        });
        ed.querySelectorAll('.slide-speaker-notes').forEach(ta => {
          ta.readOnly = true;
        });
        ed.querySelectorAll('input.onenote-checklist-checkbox').forEach(cb => {
          cb.disabled = true;
        });
        ed.querySelectorAll('.excel-formula-input').forEach(inp => {
          inp.disabled = true;
          inp.readOnly = true;
        });
      }
      document.querySelectorAll('.excel-formula-input').forEach(inp => {
        inp.disabled = true;
        inp.readOnly = true;
      });
      if (document.body.classList.contains('docx-mode') && window.DocEditor?.setReadOnly) {
        window.DocEditor.setReadOnly(true);
      }
    }

    function restoreEditingAfterReadMode() {
      const ed = $('#editor');
      const lockActive = typeof isDocLocked === 'function' ? isDocLocked() : false;
      if (ed && window.DocFlow.currentMode === 'edit') {
        const keepCanvasLocked = isPptxDocument() || !!ed.querySelector('.excel-spreadsheet-container');
        ed.contentEditable = (lockActive || keepCanvasLocked) ? 'false' : 'true';
        ed.querySelectorAll('.pptx-slide-wrapper').forEach(w => { w.contentEditable = 'false'; });
        ed.querySelectorAll('.pptx-slide-card, .slide-title-box, .slide-content-box, [data-slide], .slide-freeform-rect, .slide-nested-card, .doc-note-body, .doc-note-title, .doc-shape-text-editor, .onenote-checklist-text, .doc-header-editable, .doc-footer-editable').forEach(el => {
          el.contentEditable = lockActive ? 'false' : 'true';
          delete el.dataset.prevCe;
        });
        ed.querySelectorAll('.excel-grid-table td').forEach(td => {
          td.contentEditable = lockActive ? 'false' : 'true';
        });
        ed.querySelectorAll('.slide-speaker-notes').forEach(ta => {
          ta.readOnly = lockActive;
        });
        ed.querySelectorAll('input.onenote-checklist-checkbox').forEach(cb => {
          cb.disabled = lockActive;
        });
        ed.querySelectorAll('.excel-formula-input').forEach(inp => {
          inp.disabled = lockActive;
          inp.readOnly = lockActive;
        });
      }
      document.querySelectorAll('.excel-formula-input').forEach(inp => {
        inp.disabled = lockActive;
        inp.readOnly = lockActive;
      });
      if (document.body.classList.contains('docx-mode') && window.DocEditor?.setReadOnly) {
        window.DocEditor.setReadOnly(lockActive);
      }
    }

    const enterReadingMode = () => {
      document.body.classList.add('reading-mode');
      $('#readingModeBtn')?.classList.add('active');
      document.querySelectorAll('.slide-plus-menu.open').forEach(m => m.classList.remove('open'));
      $('#pptxSidebarAddPopover')?.classList.remove('show');
      if (window.DocFlow?.UI?.closeAllPopovers) window.DocFlow.UI.closeAllPopovers();
      window.DocFlow?.ImageManager?.deselectImage?.();
      window.DocFlow?.ImageManager?.deselectLine?.();
      if (document.activeElement && typeof document.activeElement.blur === 'function') {
        try { document.activeElement.blur(); } catch (_) { }
      }
      disableEditingInReadMode();
      showToast('Reading Mode: ON (Document editing disabled. Press Esc to exit)', 'info');
    };

    const exitReadingMode = () => {
      document.body.classList.remove('reading-mode', 'ribbon-revealed');
      $('#readingModeBtn')?.classList.remove('active');
      restoreEditingAfterReadMode();
      showToast('Reading Mode: OFF', 'info');
    };

    $('#readingModeBtn')?.addEventListener('click', () => {
      if (document.body.classList.contains('reading-mode')) {
        exitReadingMode();
      } else {
        enterReadingMode();
      }
    });

    $('#exitReadingModeBtn')?.addEventListener('click', exitReadingMode);

    // Floating Action Bar buttons in Read Mode
    $('#readModeUndoBtn')?.addEventListener('click', () => {
      window.DocFlow.Editor?.execCmd?.('undo');
    });
    $('#readModeRedoBtn')?.addEventListener('click', () => {
      window.DocFlow.Editor?.execCmd?.('redo');
    });
    $('#readModeBoldBtn')?.addEventListener('click', () => {
      window.DocFlow.Editor?.execCmd?.('bold');
    });
    $('#readModeItalicBtn')?.addEventListener('click', () => {
      window.DocFlow.Editor?.execCmd?.('italic');
    });
    $('#readModeUnderlineBtn')?.addEventListener('click', () => {
      window.DocFlow.Editor?.execCmd?.('underline');
    });
    $('#readModeSaveBtn')?.addEventListener('click', () => {
      if (window.DocFlow.currentMode === 'view') {
        window.DocFlow.PDF?.downloadCurrentPdf?.();
      } else {
        $('#saveDropdown')?.classList.toggle('show');
      }
    });
    $('#readModeFindBtn')?.addEventListener('click', () => {
      window.DocFlow.Find?.toggleFindBar?.();
    });
    $('#readModeCommentBtn')?.addEventListener('click', () => {
      $('#viewAddCommentBtn')?.click();
    });
    $('#readModeToggleRibbonBtn')?.addEventListener('click', () => {
      const revealed = document.body.classList.toggle('ribbon-revealed');
      showToast(revealed ? 'Ribbon toolbar revealed in Read Mode' : 'Ribbon toolbar hidden', 'info');
    });

    document.addEventListener('keydown', e => {
      if (e.key === 'Escape' && document.body.classList.contains('reading-mode')) {
        if (document.body.classList.contains('ribbon-revealed')) {
          document.body.classList.remove('ribbon-revealed');
        } else {
          exitReadingMode();
        }
      }
    });

    $('#ribbonFullscreenBtn')?.addEventListener('click', () => window.DocFlow.UI?.toggleFullscreen());

    $('#editorZoomInBtn')?.addEventListener('click', () => {
      if (window.DocFlow?.currentMode === 'view' && window.DocFlow?.PDF?.setPdfZoom) {
        const cur = window.DocFlow.PDF.getZoomPct?.() || 100;
        window.DocFlow.PDF.setPdfZoom(cur + 25);
        return;
      }
      const base = document.body.classList.contains('docx-mode') ? (window.DocEditor?.getZoom?.() || currentZoom) : currentZoom;
      setEditorZoom(base + 10);
    });
    $('#editorZoomOutBtn')?.addEventListener('click', () => {
      if (window.DocFlow?.currentMode === 'view' && window.DocFlow?.PDF?.setPdfZoom) {
        const cur = window.DocFlow.PDF.getZoomPct?.() || 100;
        window.DocFlow.PDF.setPdfZoom(cur - 25);
        return;
      }
      const base = document.body.classList.contains('docx-mode') ? (window.DocEditor?.getZoom?.() || currentZoom) : currentZoom;
      setEditorZoom(base - 10);
    });
    $('#editorZoomResetBtn')?.addEventListener('click', () => {
      if (window.DocFlow?.currentMode === 'view' && window.DocFlow?.PDF?.setPdfZoom) {
        window.DocFlow.PDF.setPdfZoom(100);
        return;
      }
      setEditorZoom(100);
    });

    // Clear All Recent Documents & Close All Open Files (Issue 1)
    $('#clearRecentBtn')?.addEventListener('click', (e) => {
      e?.stopPropagation();
      Recent.clearAll();
    });

    $('#clearAllCancelBtn')?.addEventListener('click', (e) => {
      e?.stopPropagation();
      const box = $('#clearAllWarningBox');
      if (box) box.style.display = 'none';
    });

    $('#clearAllConfirmBtn')?.addEventListener('click', (e) => {
      e?.stopPropagation();
      const box = $('#clearAllWarningBox');
      if (box) box.style.display = 'none';
      window.DocFlow?.UI?.Tabs?.closeAll();
      Recent.clear();
      showToast('All open files closed', 'info');
    });

    // 10. Dedicated Excel Ribbon Selection Management (Issue 2 & Issue 5)
    function clearExcelSelections(table) {
      if (!table) table = document.querySelector('.excel-grid-table') || document.querySelector('#editor table');
      if (!table) return;
      table.querySelectorAll('td.excel-cell-selected, td.excel-row-selected, td.excel-col-selected, td.excel-cell-focus').forEach(c => {
        c.classList.remove('excel-cell-selected', 'excel-row-selected', 'excel-col-selected', 'excel-cell-focus', 'excel-sel-top', 'excel-sel-bottom', 'excel-sel-left', 'excel-sel-right');
      });
      table.querySelectorAll('tr.excel-row-selected, th.excel-row-selected, th.excel-col-selected').forEach(el => {
        el.classList.remove('excel-row-selected', 'excel-col-selected');
      });
      window._activeExcelCell = null;
      if (document.activeElement && table.contains(document.activeElement)) {
        try { document.activeElement.blur(); } catch (_) { }
      }
    }

    $('#excelSelectRowBtn')?.addEventListener('click', () => {
      if (!requireExcelExtensionAction()) return;
      const cell = getActiveTableCell();
      const table = cell ? cell.closest('.excel-grid-table, table') : document.querySelector('.excel-grid-table');
      if (!table || !cell) {
        showToast('Click inside a spreadsheet cell first to select its row', 'info');
        return;
      }
      clearExcelSelections(table);
      const tr = cell.closest('tr');
      if (tr) {
        tr.classList.add('excel-row-selected');
        const rowHdr = tr.querySelector('.excel-row-hdr') || tr.querySelector('th');
        if (rowHdr) rowHdr.classList.add('excel-row-selected');
        tr.querySelectorAll('td').forEach(td => {
          td.classList.add('excel-cell-selected', 'excel-row-selected');
        });
        const rowNum = rowHdr?.textContent?.trim() || (tr.rowIndex !== undefined ? tr.rowIndex : '');
        showToast(`Row ${rowNum} selected`, 'info');
      }
      restoreCellFocus(cell);
    });

    $('#excelSelectColBtn')?.addEventListener('click', () => {
      if (!requireExcelExtensionAction()) return;
      const cell = getActiveTableCell();
      const table = cell ? cell.closest('.excel-grid-table, table') : document.querySelector('.excel-grid-table');
      if (!table || !cell) {
        showToast('Click inside a spreadsheet cell first to select its column', 'info');
        return;
      }
      clearExcelSelections(table);
      const colIdx = cell.cellIndex;
      const theadTr = table.querySelector('thead tr');
      const tbody = table.querySelector('tbody') || table;

      let colName = '';
      if (theadTr && theadTr.children[colIdx]) {
        const th = theadTr.children[colIdx];
        th.classList.add('excel-col-selected');
        colName = th.textContent.trim();
      }
      tbody.querySelectorAll('tr').forEach(r => {
        const td = r.children[colIdx];
        if (td && td.tagName === 'TD') {
          td.classList.add('excel-cell-selected', 'excel-col-selected');
        }
      });
      showToast(`Column ${colName || colIdx} selected`, 'info');
      restoreCellFocus(cell);
    });

    $('#excelSelectMultipleBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      if (!requireExcelExtensionAction()) return;
      const pop = $('#excelSelectMultiplePopover');
      const btn = $('#excelSelectMultipleBtn');
      if (pop && btn) window.DocFlow.UI.positionPopover(btn, pop);
    });

    // In-Container Excel Multiple Selection Modal (Bug 4)
    function openExcelSelectMultipleModal(initialMode = 'rows') {
      if (!requireExcelExtensionAction()) return;
      const table = document.querySelector('.excel-grid-table') || document.querySelector('#editor table');
      if (!table) {
        showToast('Open or create a spreadsheet table first', 'info');
        return;
      }
      $('#excelSelectMultiplePopover')?.classList.remove('show');

      const setMode = mode => {
        $('#excelSelModeRowsBtn')?.classList.toggle('active', mode === 'rows');
        $('#excelSelModeColsBtn')?.classList.toggle('active', mode === 'cols');
        $('#excelSelModeBothBtn')?.classList.toggle('active', mode === 'both');

        const rowGroup = $('#excelSelRowGroup');
        const colGroup = $('#excelSelColGroup');
        if (rowGroup) rowGroup.style.display = (mode === 'rows' || mode === 'both') ? 'block' : 'none';
        if (colGroup) colGroup.style.display = (mode === 'cols' || mode === 'both') ? 'block' : 'none';

        if (mode === 'cols') {
          setTimeout(() => $('#excelSelColInput')?.focus(), 50);
        } else {
          setTimeout(() => $('#excelSelRowInput')?.focus(), 50);
        }
      };

      const btnRows = $('#excelSelModeRowsBtn');
      if (btnRows) btnRows.onclick = () => setMode('rows');
      const btnCols = $('#excelSelModeColsBtn');
      if (btnCols) btnCols.onclick = () => setMode('cols');
      const btnBoth = $('#excelSelModeBothBtn');
      if (btnBoth) btnBoth.onclick = () => setMode('both');

      setMode(initialMode);
      window.DocFlow.UI?.openModal?.('#excelSelectMultipleModal');
    }

    $('#excelSelectMultipleRowsOpt')?.addEventListener('click', () => openExcelSelectMultipleModal('rows'));
    $('#excelSelectMultipleColsOpt')?.addEventListener('click', () => openExcelSelectMultipleModal('cols'));
    $('#excelSelectMultipleBothOpt')?.addEventListener('click', () => openExcelSelectMultipleModal('both'));

    $('#excelSelectMultipleCloseBtn')?.addEventListener('click', () => window.DocFlow.UI?.closeModal?.('#excelSelectMultipleModal'));
    $('#excelSelectMultipleCancelBtn')?.addEventListener('click', () => window.DocFlow.UI?.closeModal?.('#excelSelectMultipleModal'));

    $('#excelSelectMultipleApplyBtn')?.addEventListener('click', () => {
      const table = document.querySelector('#editor table');
      if (!table) return;

      const theadTr = table.querySelector('thead tr');
      const tbody = table.querySelector('tbody') || table;

      const isRowsActive = $('#excelSelModeRowsBtn')?.classList.contains('active') || $('#excelSelModeBothBtn')?.classList.contains('active');
      const isColsActive = $('#excelSelModeColsBtn')?.classList.contains('active') || $('#excelSelModeBothBtn')?.classList.contains('active');

      const rowInput = isRowsActive ? ($('#excelSelRowInput')?.value || '').trim() : '';
      const colInput = isColsActive ? ($('#excelSelColInput')?.value || '').trim() : '';

      if (!rowInput && !colInput) {
        showToast('Please enter row numbers or column letters to select', 'warning');
        return;
      }

      clearExcelSelections(table);
      let selectedRowsCount = 0;
      let selectedColsCount = 0;

      const parseCol = token => {
        token = token.trim().toUpperCase();
        if (/^\d+$/.test(token)) return parseInt(token, 10);
        let col = 0;
        for (let i = 0; i < token.length; i++) col = col * 26 + (token.charCodeAt(i) - 64);
        return col;
      };

      // Select Rows
      if (rowInput) {
        const targetRows = new Set();
        const rParts = rowInput.split(',').map(s => s.trim()).filter(Boolean);
        rParts.forEach(p => {
          if (p.includes('-')) {
            const [s, e] = p.split('-').map(n => parseInt(n.trim(), 10));
            if (!isNaN(s) && !isNaN(e)) {
              for (let r = Math.min(s, e); r <= Math.max(s, e); r++) targetRows.add(r);
            }
          } else {
            const num = parseInt(p, 10);
            if (!isNaN(num)) targetRows.add(num);
          }
        });

        const allRows = Array.from(tbody.querySelectorAll('tr'));
        allRows.forEach((tr, rIdx) => {
          const rowHdr = tr.querySelector('.excel-row-hdr') || tr.querySelector('th');
          const rowNum = rowHdr ? parseInt(rowHdr.textContent.trim(), 10) : (rIdx + 1);
          if (targetRows.has(rowNum)) {
            tr.classList.add('excel-row-selected');
            if (rowHdr) rowHdr.classList.add('excel-row-selected');
            tr.querySelectorAll('td').forEach(td => {
              td.classList.add('excel-cell-selected', 'excel-row-selected');
            });
            selectedRowsCount++;
          }
        });
      }

      // Select Columns
      if (colInput && theadTr) {
        const targetCols = new Set();
        const cParts = colInput.split(',').map(s => s.trim()).filter(Boolean);
        cParts.forEach(p => {
          if (p.includes('-')) {
            const [sStr, eStr] = p.split('-');
            const s = parseCol(sStr);
            const e = parseCol(eStr);
            if (s > 0 && e > 0) {
              for (let c = Math.min(s, e); c <= Math.max(s, e); c++) targetCols.add(c);
            }
          } else {
            const col = parseCol(p);
            if (col > 0) targetCols.add(col);
          }
        });

        targetCols.forEach(colIndex => {
          if (theadTr.children[colIndex]) {
            theadTr.children[colIndex].classList.add('excel-col-selected');
            tbody.querySelectorAll('tr').forEach(r => {
              const td = r.children[colIndex];
              if (td && td.tagName === 'TD') {
                td.classList.add('excel-cell-selected', 'excel-col-selected');
              }
            });
            selectedColsCount++;
          }
        });
      }

      window.DocFlow.UI?.closeModal?.('#excelSelectMultipleModal');

      if (selectedRowsCount > 0 && selectedColsCount > 0) {
        showToast(`Selected ${selectedRowsCount} row(s) and ${selectedColsCount} column(s)`, 'success');
      } else if (selectedRowsCount > 0) {
        showToast(`Selected ${selectedRowsCount} row(s)`, 'success');
      } else if (selectedColsCount > 0) {
        showToast(`Selected ${selectedColsCount} column(s)`, 'success');
      } else {
        showToast('No matching rows or columns found in table', 'warning');
      }
    });

    // Deselect Row & Column Handlers (Issue 2 & Issue 5)
    const handleExcelDeselect = () => {
      if (!requireExcelExtensionAction()) return;
      const table = document.querySelector('.excel-grid-table');
      if (!table) {
        showToast('No spreadsheet table found', 'info');
        return;
      }
      clearExcelSelections(table);
      showToast('Spreadsheet selections cleared (All rows & columns deselected)', 'info');
    };

    $('#excelDeselectBtn')?.addEventListener('click', handleExcelDeselect);
    $('#excelDeselectOpt')?.addEventListener('click', () => {
      $('#excelSelectMultiplePopover')?.classList.remove('show');
      handleExcelDeselect();
    });

    // Helper: Code & Markdown snippet insertion
    const insertSnippetIntoEditor = (snippet, wrapPrefix = '', wrapSuffix = '') => {
      const ed = $('#editor');
      if (!ed) return;
      window.DocFlow.Editor?.saveSnapshot?.();
      ed.focus();
      window.DocFlow.Editor?.restoreSelection?.();
      const pre = ed.querySelector('pre.md-code-view, pre.html-code-view');
      const targetContainer = pre || ed;

      const sel = window.getSelection();
      if (sel && sel.rangeCount && targetContainer.contains(sel.getRangeAt(0).commonAncestorContainer)) {
        const range = sel.getRangeAt(0);
        const selectedText = range.toString();
        const textToInsert = (wrapPrefix || wrapSuffix)
          ? (wrapPrefix + (selectedText || snippet) + wrapSuffix)
          : snippet;

        range.deleteContents();
        const node = document.createTextNode(textToInsert);
        range.insertNode(node);
        range.setStartAfter(node);
        range.setEndAfter(node);
        sel.removeAllRanges();
        sel.addRange(range);
        window.DocFlow.Editor?.saveSelection?.();
      } else {
        const textToInsert = (wrapPrefix || wrapSuffix) ? (wrapPrefix + snippet + wrapSuffix) : snippet;
        const node = document.createTextNode(textToInsert);
        targetContainer.appendChild(node);
        try {
          const range = document.createRange();
          range.setStartAfter(node);
          range.setEndAfter(node);
          if (sel) {
            sel.removeAllRanges();
            sel.addRange(range);
          }
          window.DocFlow.Editor?.saveSelection?.();
        } catch (_) { }
      }
      window.DocFlow.Editor?.notifyChange?.();
      window.DocFlow.Editor?.saveSnapshot?.();
      window.DocFlow.Editor?.focusEditor?.();
    };
    window.DocFlow.insertSnippetIntoEditor = insertSnippetIntoEditor;

    // Helper: Markdown Table Aligner & Formatter (Issue 3)
    function formatMarkdownTables(content) {
      if (!content) return '';
      const lines = content.split('\n');
      const result = [];
      let tableLines = [];

      const flushTable = () => {
        if (tableLines.length === 0) return;
        const parsedRows = tableLines.map(line => {
          const rawCells = line.split('|');
          let cells = rawCells.map(c => c.trim());
          if (cells[0] === '') cells.shift();
          if (cells[cells.length - 1] === '') cells.pop();
          return cells;
        });

        const maxCols = Math.max(...parsedRows.map(r => r.length));
        if (maxCols === 0) {
          result.push(...tableLines);
          tableLines = [];
          return;
        }

        parsedRows.forEach(r => {
          while (r.length < maxCols) r.push('');
        });

        const colWidths = Array(maxCols).fill(3);
        parsedRows.forEach((row, rIdx) => {
          row.forEach((cell, cIdx) => {
            colWidths[cIdx] = Math.max(colWidths[cIdx], cell.length);
          });
        });

        parsedRows.forEach((row, rIdx) => {
          const formattedCells = row.map((cell, cIdx) => {
            const width = colWidths[cIdx];
            if (rIdx === 1 && /^:?-+:?$/.test(cell)) {
              const leftAlign = cell.startsWith(':');
              const rightAlign = cell.endsWith(':');
              if (leftAlign && rightAlign) return ':' + '-'.repeat(Math.max(1, width - 2)) + ':';
              if (leftAlign) return ':' + '-'.repeat(Math.max(1, width - 1));
              if (rightAlign) return '-'.repeat(Math.max(1, width - 1)) + ':';
              return '-'.repeat(width);
            }
            return cell.padEnd(width, ' ');
          });
          result.push('| ' + formattedCells.join(' | ') + ' |');
        });

        tableLines = [];
      };

      for (let i = 0; i < lines.length; i++) {
        const line = lines[i];
        if (line.trim().startsWith('|') || (line.includes('|') && line.trim().endsWith('|'))) {
          tableLines.push(line);
        } else {
          flushTable();
          result.push(line);
        }
      }
      flushTable();
      return result.join('\n');
    }

    // Helper: Markdown TOC Generator (Issue 3)
    function generateMarkdownToc(content) {
      if (!content) return '';
      const lines = content.split('\n');
      const headings = [];
      for (const line of lines) {
        const match = line.match(/^(#{1,6})\s+(.+)$/);
        if (match) {
          const level = match[1].length;
          const text = match[2].trim();
          const slug = text.toLowerCase().replace(/[^\w\s-]/g, '').replace(/\s+/g, '-');
          headings.push({ level, text, slug });
        }
      }
      if (headings.length === 0) {
        return '## Table of Contents\n\n*(No headings found in document)*\n\n';
      }
      let toc = '## Table of Contents\n\n';
      const minLevel = Math.min(...headings.map(h => h.level));
      for (const h of headings) {
        const indent = '  '.repeat(Math.max(0, h.level - minLevel));
        toc += `${indent}- [${h.text}](#${h.slug})\n`;
      }
      return toc + '\n';
    }

    // 11. Dedicated Markdown (MD) Ribbon Panel Controls (Issue 3)
    $('#mdFormatMenuBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      const pop = $('#mdFormatPopover');
      const btn = $('#mdFormatMenuBtn');
      if (pop && btn) window.DocFlow.UI.positionPopover(btn, pop);
    });

    $$('#mdFormatPopover .spacing-opt-item[data-md-action]').forEach(item => {
      item.addEventListener('click', () => {
        const action = item.dataset.mdAction;
        $('#mdFormatPopover')?.classList.remove('show');
        switch (action) {
          case 'h1': insertSnippetIntoEditor('# Heading 1\n'); break;
          case 'h2': insertSnippetIntoEditor('## Heading 2\n'); break;
          case 'h3': insertSnippetIntoEditor('### Heading 3\n'); break;
          case 'h4': insertSnippetIntoEditor('#### Heading 4\n'); break;
          case 'h5': insertSnippetIntoEditor('##### Heading 5\n'); break;
          case 'h6': insertSnippetIntoEditor('###### Heading 6\n'); break;
          case 'bold': insertSnippetIntoEditor('**Bold Text**'); break;
          case 'italic': insertSnippetIntoEditor('*Italic Text*'); break;
          case 'strike': insertSnippetIntoEditor('~~Strikethrough~~'); break;
          case 'mark': insertSnippetIntoEditor('==Highlight=='); break;
          case 'sub': insertSnippetIntoEditor('~Subscript~'); break;
          case 'sup': insertSnippetIntoEditor('^Superscript^'); break;
          case 'kbd': insertSnippetIntoEditor('<kbd>Ctrl</kbd>'); break;
          case 'codeblock': insertSnippetIntoEditor('\n```javascript\n// code here\n```\n'); break;
          case 'inlinecode': insertSnippetIntoEditor('`code`'); break;
          case 'quote': insertSnippetIntoEditor('> Blockquote\n'); break;
          case 'callout': insertSnippetIntoEditor('> [!NOTE]\n> Important information here\n'); break;
          case 'ul': insertSnippetIntoEditor('- List item\n'); break;
          case 'ol': insertSnippetIntoEditor('1. Numbered item\n'); break;
          case 'task': insertSnippetIntoEditor('- [ ] Task item\n'); break;
          case 'deflist': insertSnippetIntoEditor('\nTerm\n: Definition goes here\n'); break;
          case 'table': insertSnippetIntoEditor('\n| Column 1 | Column 2 | Column 3 |\n| :--- | :--- | :--- |\n| Data 1 | Data 2 | Data 3 |\n\n'); break;
          case 'align-table': {
            const ed = $('#editor');
            if (ed) {
              const pre = ed.querySelector('pre.md-code-view');
              const raw = pre ? pre.textContent : (ed.textContent || '');
              if (raw.trim()) {
                const formatted = formatMarkdownTables(raw);
                if (pre) pre.textContent = formatted;
                else ed.textContent = formatted;
                window.DocFlow.Editor?.notifyChange?.();
                showToast('Markdown tables aligned and formatted', 'success');
              }
            }
            break;
          }
          case 'link': insertSnippetIntoEditor('[Link text](https://example.com)'); break;
          case 'image': insertSnippetIntoEditor('![Alt text](https://images.unsplash.com/photo-1579783902614-a3fb3927b675?w=600)'); break;
          case 'math': insertSnippetIntoEditor('\n$$\nf(x) = \\int_{-\\infty}^\\infty \\hat{f}(\\xi)\\,e^{2 \\pi i \\xi x}\\,d\\xi\n$$\n'); showToast('LaTeX math block inserted', 'info'); break;
          case 'mermaid': insertSnippetIntoEditor('\n```mermaid\ngraph TD\n    A[Start] --> B{Process}\n    B -->|Success| C[Finish]\n    B -->|Retry| A\n```\n'); showToast('Mermaid diagram inserted', 'info'); break;
          case 'footnote': insertSnippetIntoEditor('[^1]', '', '\n\n[^1]: Footnote description here.\n'); showToast('Footnote reference inserted', 'info'); break;
          case 'footnote-def': insertSnippetIntoEditor('\n[^1]: Detailed footnote explanation and reference source.\n'); showToast('Footnote definition block inserted', 'info'); break;
          case 'badge': insertSnippetIntoEditor('![Status](https://img.shields.io/badge/status-active-brightgreen)\n'); showToast('Status shield badge inserted', 'info'); break;
          case 'details': insertSnippetIntoEditor('\n<details>\n<summary>Click to view details</summary>\n\nDetailed content goes here...\n\n</details>\n'); showToast('Collapsible details inserted', 'info'); break;
          case 'callout-warn': insertSnippetIntoEditor('> [!WARNING]\n> High-priority warning or critical instruction here.\n'); showToast('Warning callout inserted', 'info'); break;
          case 'callout-tip': insertSnippetIntoEditor('> [!TIP]\n> Helpful hint or performance best practice here.\n'); showToast('Tip callout inserted', 'info'); break;
          case 'task-done': insertSnippetIntoEditor('- [x] Completed task item\n'); break;
          case 'hr': insertSnippetIntoEditor('\n---\n'); break;
        }
      });
    });

    // Helper: Clean & Beautify Markdown (Bug 1)
    function cleanMarkdown(raw) {
      if (!raw || typeof raw !== 'string') return '';
      let text = raw.replace(/\r\n/g, '\n');

      // 1. Remove trailing spaces on lines
      let lines = text.split('\n').map(l => l.trimEnd());

      // 2. Normalize headings (ensure clean blank line before and after # headings)
      const formattedLines = [];
      for (let i = 0; i < lines.length; i++) {
        const l = lines[i];
        const isHeading = /^#{1,6}\s+/.test(l.trim());
        if (isHeading && formattedLines.length > 0 && formattedLines[formattedLines.length - 1].trim() !== '') {
          formattedLines.push('');
        }
        formattedLines.push(l);
        if (isHeading && i < lines.length - 1 && lines[i + 1].trim() !== '') {
          formattedLines.push('');
        }
      }

      // 3. Normalize multiple blank lines (max 2 consecutive newlines)
      let cleaned = formattedLines.join('\n').replace(/\n{3,}/g, '\n\n');

      // 4. Align & format markdown tables
      cleaned = formatMarkdownTables(cleaned);

      return cleaned.trim() + '\n';
    }

    // Helper: Robust HTML to Markdown Converter (Bug 1)
    function htmlToMarkdown(input) {
      if (!input) return '';
      let str = input.trim();

      // Check if input is escaped HTML inside pre
      const parser = new DOMParser();
      let doc = parser.parseFromString(str, 'text/html');
      const singlePre = doc.body.querySelector('pre.md-code-view, pre.html-code-view, pre');
      if (singlePre && doc.body.children.length === 1) {
        const inner = singlePre.innerText || singlePre.textContent || '';
        if (/<[a-zA-Z][\s\S]*>/i.test(inner)) {
          doc = parser.parseFromString(inner, 'text/html');
        }
      }

      function walk(node) {
        if (!node) return '';
        if (node.nodeType === Node.TEXT_NODE) return node.nodeValue;
        if (node.nodeType !== Node.ELEMENT_NODE) return '';

        const tag = node.tagName.toLowerCase();
        const children = Array.from(node.childNodes).map(walk).join('');

        switch (tag) {
          case 'h1': return `\n\n# ${children.trim()}\n\n`;
          case 'h2': return `\n\n## ${children.trim()}\n\n`;
          case 'h3': return `\n\n### ${children.trim()}\n\n`;
          case 'h4': return `\n\n#### ${children.trim()}\n\n`;
          case 'h5': return `\n\n##### ${children.trim()}\n\n`;
          case 'h6': return `\n\n###### ${children.trim()}\n\n`;
          case 'p': return `\n\n${children.trim()}\n\n`;
          case 'br': return '  \n';
          case 'hr': return '\n\n---\n\n';
          case 'strong':
          case 'b': return `**${children.trim()}**`;
          case 'em':
          case 'i': return `*${children.trim()}*`;
          case 's':
          case 'del':
          case 'strike': return `~~${children.trim()}~~`;
          case 'mark': return `==${children.trim()}==`;
          case 'sub': return `~${children.trim()}~`;
          case 'sup': return `^${children.trim()}^`;
          case 'kbd': return `<kbd>${children.trim()}</kbd>`;
          case 'code':
            if (node.parentNode && node.parentNode.tagName.toLowerCase() === 'pre') return children;
            return `\`${children.trim()}\``;
          case 'pre': {
            const codeEl = node.querySelector('code');
            const langClass = (codeEl ? codeEl.className : node.className) || '';
            const m = langClass.match(/language-([a-zA-Z0-9_-]+)/);
            const lang = m ? m[1] : '';
            const codeText = codeEl ? (codeEl.innerText || codeEl.textContent) : (node.innerText || node.textContent);
            return `\n\n\`\`\`${lang}\n${codeText.replace(/^\n+|\n+$/g, '')}\n\`\`\`\n\n`;
          }
          case 'blockquote': {
            const lines = children.trim().split('\n');
            return '\n\n' + lines.map(l => `> ${l}`).join('\n') + '\n\n';
          }
          case 'a': {
            const href = node.getAttribute('href') || '#';
            const title = node.getAttribute('title');
            const titlePart = title ? ` "${title}"` : '';
            return `[${children.trim() || href}](${href}${titlePart})`;
          }
          case 'img': {
            const src = node.getAttribute('src') || '';
            const alt = node.getAttribute('alt') || 'image';
            const title = node.getAttribute('title');
            const titlePart = title ? ` "${title}"` : '';
            return `![${alt}](${src}${titlePart})`;
          }
          case 'ul': {
            const items = Array.from(node.children).filter(c => c.tagName.toLowerCase() === 'li');
            const listText = items.map(li => {
              const ch = Array.from(li.childNodes).map(walk).join('').trim();
              return `- ${ch}`;
            }).join('\n');
            return `\n\n${listText}\n\n`;
          }
          case 'ol': {
            const items = Array.from(node.children).filter(c => c.tagName.toLowerCase() === 'li');
            let idx = 1;
            const listText = items.map(li => {
              const ch = Array.from(li.childNodes).map(walk).join('').trim();
              return `${idx++}. ${ch}`;
            }).join('\n');
            return `\n\n${listText}\n\n`;
          }
          case 'table': {
            const rows = Array.from(node.querySelectorAll('tr'));
            if (!rows.length) return '';
            const matrix = rows.map(r => {
              const cells = Array.from(r.querySelectorAll('th, td'));
              return cells.map(c => Array.from(c.childNodes).map(walk).join('').trim().replace(/\|/g, '\\|').replace(/\n+/g, ' '));
            });
            const colCount = Math.max(...matrix.map(r => r.length), 1);
            const headerRow = matrix[0] || [];
            while (headerRow.length < colCount) headerRow.push('');
            let mdTable = '\n\n| ' + headerRow.join(' | ') + ' |\n';
            mdTable += '| ' + Array(colCount).fill('---').join(' | ') + ' |\n';
            for (let i = 1; i < matrix.length; i++) {
              const dataRow = matrix[i];
              while (dataRow.length < colCount) dataRow.push('');
              mdTable += '| ' + dataRow.join(' | ') + ' |\n';
            }
            return mdTable + '\n';
          }
          case 'script':
          case 'style':
          case 'head':
          case 'meta':
          case 'link':
            return '';
          default:
            return children;
        }
      }

      return walk(doc.body).replace(/\r\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
    }

    // Unique Markdown Productivity Tools (MD Stats Panel - Issue 4)
    $('#mdStatsBtn')?.addEventListener('click', () => {
      const activeTab = window.DocFlow?.UI?.Tabs?.get(window.DocFlow?.UI?.Tabs?.activeId);
      const tabName = (activeTab?.name || '').toLowerCase();
      const fileType = (activeTab?.fileType || activeTab?.type || '').toLowerCase();
      const isMd = tabName.endsWith('.md') || tabName.endsWith('.markdown') || fileType === 'md' || fileType === 'markdown';
      if (!isMd) {
        showToast('Markdown Stats is only available for Markdown (.md) files', 'warning');
        return;
      }

      window.DocFlow.Editor?.saveSelection?.();
      const content = getCodeEditorContent('md');
      const words = (content.match(/\b\w+\b/g) || []).length;
      const chars = content.length;
      const charsNoSpace = content.replace(/\s+/g, '').length;
      const lines = content ? content.split('\n').length : 0;
      const h1Count = (content.match(/^#\s+/gm) || []).length;
      const h2Count = (content.match(/^##\s+/gm) || []).length;
      const h3Count = (content.match(/^###\s+/gm) || []).length;
      const hAllCount = (content.match(/^#{1,6}\s+/gm) || []).length;
      const paragraphs = content.split(/\n\s*\n/).filter(p => p.trim().length > 0).length;
      const codeBlocks = (content.match(/```[\s\S]*?```/g) || []).length;
      const inlineCodes = (content.match(/`[^`\n]+`/g) || []).length;
      const links = (content.match(/\[([^\]]+)\]\(([^)]+)\)/g) || []).length;
      const images = (content.match(/!\[([^\]]*)\]\(([^)]+)\)/g) || []).length;
      const readMin = Math.max(1, Math.ceil(words / 200));
      const speakMin = Math.max(1, Math.ceil(words / 130));

      const container = $('#mdStatsContainer');
      if (container) {
        container.innerHTML = `
          <div style="display:grid;grid-template-columns:repeat(auto-fit, minmax(130px, 1fr));gap:12px;margin-bottom:16px;">
            <div style="background:var(--bg-secondary);border:1px solid var(--border);border-radius:8px;padding:12px;text-align:center;">
              <div style="font-size:22px;font-weight:700;color:var(--accent);">${words}</div>
              <div style="font-size:11.5px;color:var(--text-muted);margin-top:2px;font-weight:600;"><i class="fas fa-font"></i> Words</div>
            </div>
            <div style="background:var(--bg-secondary);border:1px solid var(--border);border-radius:8px;padding:12px;text-align:center;">
              <div style="font-size:22px;font-weight:700;color:#10b981;">${chars}</div>
              <div style="font-size:11.5px;color:var(--text-muted);margin-top:2px;font-weight:600;"><i class="fas fa-keyboard"></i> Characters</div>
            </div>
            <div style="background:var(--bg-secondary);border:1px solid var(--border);border-radius:8px;padding:12px;text-align:center;">
              <div style="font-size:22px;font-weight:700;color:#f59e0b;">${charsNoSpace}</div>
              <div style="font-size:11.5px;color:var(--text-muted);margin-top:2px;font-weight:600;"><i class="fas fa-compress"></i> No Spaces</div>
            </div>
            <div style="background:var(--bg-secondary);border:1px solid var(--border);border-radius:8px;padding:12px;text-align:center;">
              <div style="font-size:22px;font-weight:700;color:#8b5cf6;">${lines}</div>
              <div style="font-size:11.5px;color:var(--text-muted);margin-top:2px;font-weight:600;"><i class="fas fa-align-left"></i> Lines</div>
            </div>
          </div>

          <div style="background:var(--bg-secondary);border:1px solid var(--border);border-radius:8px;padding:14px;margin-bottom:14px;">
            <div style="font-size:12px;font-weight:700;color:var(--text-primary);margin-bottom:10px;display:flex;align-items:center;gap:6px;">
              <i class="fas fa-chart-pie" style="color:var(--accent);"></i> Structure & Elements Breakdown
            </div>
            <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px 16px;font-size:12px;">
              <div style="display:flex;justify-content:space-between;padding:4px 0;border-bottom:1px dashed var(--border);">
                <span style="color:var(--text-secondary);">Headings (Total):</span>
                <span style="font-weight:600;color:var(--text-primary);">${hAllCount} (H1:${h1Count}, H2:${h2Count}, H3:${h3Count})</span>
              </div>
              <div style="display:flex;justify-content:space-between;padding:4px 0;border-bottom:1px dashed var(--border);">
                <span style="color:var(--text-secondary);">Paragraphs:</span>
                <span style="font-weight:600;color:var(--text-primary);">${paragraphs}</span>
              </div>
              <div style="display:flex;justify-content:space-between;padding:4px 0;border-bottom:1px dashed var(--border);">
                <span style="color:var(--text-secondary);">Code Blocks:</span>
                <span style="font-weight:600;color:var(--text-primary);">${codeBlocks} (Inline: ${inlineCodes})</span>
              </div>
              <div style="display:flex;justify-content:space-between;padding:4px 0;border-bottom:1px dashed var(--border);">
                <span style="color:var(--text-secondary);">Links & Images:</span>
                <span style="font-weight:600;color:var(--text-primary);">${links} links, ${images} images</span>
              </div>
            </div>
          </div>

          <div style="display:grid;grid-template-columns:1fr 1fr;gap:12px;">
            <div style="background:var(--bg-secondary);border:1px solid var(--border);border-radius:8px;padding:12px;display:flex;align-items:center;gap:12px;">
              <div style="width:36px;height:36px;border-radius:8px;background:rgba(2,132,199,0.12);display:flex;align-items:center;justify-content:center;color:var(--accent);font-size:16px;">
                <i class="fas fa-book-open"></i>
              </div>
              <div>
                <div style="font-size:13px;font-weight:700;color:var(--text-primary);">~${readMin} min</div>
                <div style="font-size:11px;color:var(--text-muted);">Estimated Reading Time (200 wpm)</div>
              </div>
            </div>
            <div style="background:var(--bg-secondary);border:1px solid var(--border);border-radius:8px;padding:12px;display:flex;align-items:center;gap:12px;">
              <div style="width:36px;height:36px;border-radius:8px;background:rgba(16,185,129,0.12);display:flex;align-items:center;justify-content:center;color:#10b981;font-size:16px;">
                <i class="fas fa-microphone"></i>
              </div>
              <div>
                <div style="font-size:13px;font-weight:700;color:var(--text-primary);">~${speakMin} min</div>
                <div style="font-size:11px;color:var(--text-muted);">Estimated Speaking Time (130 wpm)</div>
              </div>
            </div>
          </div>
        `;
      }
      window.DocFlow.UI?.openModal?.('#mdStatsModal');
    });

    $('#mdStatsCloseBtn')?.addEventListener('click', () => {
      window.DocFlow.UI?.closeModal?.('#mdStatsModal');
      window.DocFlow.Editor?.focusEditor?.();
    });
    $('#mdStatsDoneBtn')?.addEventListener('click', () => {
      window.DocFlow.UI?.closeModal?.('#mdStatsModal');
      window.DocFlow.Editor?.focusEditor?.();
    });

    $('#mdBeautifyBtn')?.addEventListener('click', () => {
      const activeTab = window.DocFlow?.UI?.Tabs?.get(window.DocFlow?.UI?.Tabs?.activeId);
      const tabName = (activeTab?.name || '').toLowerCase();
      const fileType = (activeTab?.fileType || activeTab?.type || '').toLowerCase();
      const isMd = tabName.endsWith('.md') || tabName.endsWith('.markdown') || fileType === 'md' ||
        fileType === 'markdown';

      if (!isMd) { showToast('Clean MD is only available for Markdown (.md) files', 'warning'); return; }
      const ed = $('#editor');
      if (!ed) { showToast('Editor not found', 'warning'); return; }
      // Read Markdown content
      const pre = ed.querySelector('pre.md-code-view');
      const raw = pre ? (pre.innerText || pre.textContent || '') : (ed.innerText || ed.textContent || '');
      if (raw.trim()) {
        window.DocFlow.Editor?.saveSnapshot?.();
        // Clean and normalize Markdown
        const cleaned = cleanMarkdown(raw);
        // Update the editor content
        if (pre) { pre.textContent = cleaned; } else { ed.textContent = cleaned; }
        // Notify the editor and save the updated state
        window.DocFlow.Editor?.notifyChange?.();
        window.DocFlow.Editor?.saveSnapshot?.();
        showToast('Markdown cleaned, formatted and normalized', 'success');
      } else {
        showToast('No Markdown content to clean', 'info');
      }
      window.DocFlow.Editor?.focusEditor?.();
    });

    // Unique Tool: Extract all links & references from Markdown
    $('#mdExtractLinksBtn')?.addEventListener('click', async () => {
      const content = getCodeEditorContent('md');
      if (!content.trim()) {
        showToast('No Markdown content to extract links from', 'info');
        return;
      }
      const linkRegex = /\[([^\]]+)\]\((https?:\/\/[^\s\)]+|[^\s\)]+)\)/g;
      const imgRegex = /!\[([^\]]*)\]\((https?:\/\/[^\s\)]+|[^\s\)]+)\)/g;
      const links = [];
      let m;
      while ((m = linkRegex.exec(content)) !== null) {
        links.push({ type: 'Link', text: m[1], url: m[2] });
      }
      while ((m = imgRegex.exec(content)) !== null) {
        links.push({ type: 'Image', text: m[1] || '(no alt)', url: m[2] });
      }

      if (links.length === 0) {
        showToast('No Markdown links or images found in document', 'info');
        return;
      }

      const summary = links.map((l, i) => `${i + 1}. [${l.type}] ${l.text} -> ${l.url}`).join('\n');
      try {
        await navigator.clipboard.writeText(summary);
        showToast(`Extracted ${links.length} link(s) to clipboard!`, 'success');
      } catch (_) {
        showToast(`Found ${links.length} link(s) in document`, 'info');
      }
    });

    // Unique Tool: Strip Markdown syntax to Clean Plain Text
    $('#mdStripToTextBtn')?.addEventListener('click', () => {
      const content = getCodeEditorContent('md');
      if (!content.trim()) {
        showToast('No Markdown content to strip', 'info');
        return;
      }
      window.DocFlow.Editor?.saveSnapshot?.();
      let plain = content
        .replace(/```[\s\S]*?```/g, '')
        .replace(/^#{1,6}\s+/gm, '')
        .replace(/\*\*([^*]+)\*\*/g, '$1')
        .replace(/\*([^*]+)\*/g, '$1')
        .replace(/~~([^~]+)~~/g, '$1')
        .replace(/==([^=]+)==/g, '$1')
        .replace(/`([^`]+)`/g, '$1')
        .replace(/!\[([^\]]*)\]\([^)]+\)/g, '$1')
        .replace(/\[([^\]]+)\]\([^)]+\)/g, '$1')
        .replace(/^\s*[-*+]\s+/gm, '')
        .replace(/^\s*\d+\.\s+/gm, '')
        .replace(/^\s*>\s+/gm, '')
        .replace(/\|/g, ' ')
        .replace(/[-]{3,}/g, '')
        .replace(/\n{3,}/g, '\n\n')
        .trim();

      const ed = $('#editor');
      const pre = ed?.querySelector('pre.md-code-view');
      if (pre) pre.textContent = plain;
      else if (ed) ed.textContent = plain;

      window.DocFlow.Editor?.notifyChange?.();
      window.DocFlow.Editor?.saveSnapshot?.();
      showToast('Markdown stripped to clean plain text', 'success');
    });

    // Unique Tool: Markdown Cheat Sheet Reference Modal
    $('#mdCheatSheetBtn')?.addEventListener('click', () => {
      const tbody = $('#mdCheatSheetTableBody');
      if (tbody && !tbody.children.length) {
        const cheats = [
          { el: 'Heading 1', syn: '# Heading 1', snip: '# Heading 1\n' },
          { el: 'Heading 2', syn: '## Heading 2', snip: '## Heading 2\n' },
          { el: 'Bold Text', syn: '**bold**', snip: '**Bold**' },
          { el: 'Italic Text', syn: '*italic*', snip: '*Italic*' },
          { el: 'Strikethrough', syn: '~~strikethrough~~', snip: '~~Strikethrough~~' },
          { el: 'Inline Code', syn: '`code`', snip: '`code`' },
          { el: 'Code Block', syn: '```javascript ... ```', snip: '```javascript\nconsole.log("Hello");\n```\n' },
          { el: 'Mermaid Graph', syn: '```mermaid graph TD ... ```', snip: '```mermaid\ngraph TD\nA[Start] --> B{Decision}\nB -->|Yes| C[Finish]\nB -->|No| D[Alternate]\n```\n' },
          { el: 'Blockquote', syn: '> Quote text', snip: '> Quote text\n' },
          { el: 'Task Todo', syn: '- [ ] Task item', snip: '- [ ] Task item\n' },
          { el: 'Task Done', syn: '- [x] Completed task', snip: '- [x] Completed task\n' },
          { el: 'Table', syn: '| Col 1 | Col 2 |\n| --- | --- |', snip: '| Col 1 | Col 2 |\n| :--- | :--- |\n| Val 1 | Val 2 |\n' },
          { el: 'Link', syn: '[Text](https://url.com)', snip: '[Text](https://url.com)' },
          { el: 'Image', syn: '![Alt](https://image.url)', snip: '![Alt](https://image.url)' },
          { el: 'Math LaTeX', syn: '$$ f(x) = \\int ... $$', snip: '$$\nf(x) = \\int_{-\\infty}^\\infty \\hat{f}(\\xi)\\,e^{2 \\pi i \\xi x}\\,d\\xi\n$$\n' }
        ];
        tbody.innerHTML = cheats.map((c, idx) => `
          <tr style="border-bottom:1px solid var(--border);">
            <td style="padding:10px 8px;font-weight:600;color:var(--text-primary);width:26%;word-break:break-word;">${c.el}</td>
            <td style="padding:10px 8px;font-family:var(--font-mono, monospace);font-size:11.5px;color:var(--accent);width:54%;word-break:break-word;overflow-wrap:break-word;white-space:pre-wrap;">${escHtml(c.syn)}</td>
            <td style="padding:10px 8px;width:20%;text-align:right;white-space:nowrap;">
              <button type="button" class="md-cheat-insert-btn" data-cheat-idx="${idx}">Insert</button>
            </td>
          </tr>
        `).join('');

        if (!tbody._hasClickListener) {
          tbody._hasClickListener = true;
          tbody.addEventListener('click', e => {
            const btn = e.target.closest('.md-cheat-insert-btn');
            if (!btn) return;
            e.preventDefault();
            e.stopPropagation();
            const idx = parseInt(btn.dataset.cheatIdx, 10);
            const cheat = cheats[idx];
            if (cheat) {
              window.DocFlow.UI?.closeModal?.('#mdCheatSheetModal');
              insertSnippetIntoEditor(cheat.snip);
              window.DocFlow.UI?.showToast?.(`Inserted ${cheat.el} snippet`, 'info');
              window.DocFlow.Editor?.focusEditor?.();
            }
          });
        }
      }
      window.DocFlow.Editor?.saveSelection?.();
      window.DocFlow.UI?.openModal?.('#mdCheatSheetModal');
    });

    $('#mdCheatSheetCloseBtn')?.addEventListener('click', () => {
      window.DocFlow.UI?.closeModal?.('#mdCheatSheetModal');
      window.DocFlow.Editor?.focusEditor?.();
    });
    $('#mdCheatSheetDoneBtn')?.addEventListener('click', () => {
      window.DocFlow.UI?.closeModal?.('#mdCheatSheetModal');
      window.DocFlow.Editor?.focusEditor?.();
    });

    function lintMarkdown(content) {
      const issues = [];
      const lines = content.split('\n');
      let inFence = false;
      let fenceLine = 0;
      lines.forEach((l, idx) => {
        if (/^```/.test(l.trim())) {
          if (!inFence) { inFence = true; fenceLine = idx + 1; }
          else { inFence = false; }
        }
        if (/\[([^\]]+)\]\(\s*\)/.test(l)) {
          issues.push(`Empty link target at line ${idx + 1}`);
        }
        if (/!\[([^\]]*)\]\(\s*\)/.test(l)) {
          issues.push(`Empty image source at line ${idx + 1}`);
        }
      });
      if (inFence) issues.push('Unclosed code fence (```) starting at line ' + fenceLine);
      let prevLevel = 0;
      lines.forEach((l, idx) => {
        const m = l.match(/^(#{1,6})\s+/);
        if (m) {
          const level = m[1].length;
          if (prevLevel > 0 && level > prevLevel + 1) {
            issues.push(`Heading jump (H${prevLevel} to H${level}) at line ${idx + 1}`);
          }
          prevLevel = level;
        }
      });
      return issues;
    }

    $('#mdLintBtn')?.addEventListener('click', () => {
      const content = getCodeEditorContent('md');
      if (!content.trim()) {
        showToast('No Markdown content to lint', 'warning');
        return;
      }
      const issues = lintMarkdown(content);
      if (issues.length === 0) {
        showToast('MD Lint passed! Clean structure, balanced headings, valid links.', 'success');
      } else {
        showToast(`MD Lint found ${issues.length} issue(s): ${issues.slice(0, 2).join('; ')}`, 'warning');
      }
    });

    $('#mdTocGenBtn')?.addEventListener('click', () => {
      const content = getCodeEditorContent('md');
      if (!content.trim()) {
        showToast('No Markdown content to generate TOC from', 'info');
        return;
      }
      const toc = generateMarkdownToc(content);
      if (!toc || toc.includes('_No headings found')) {
        showToast('No headings (# H1, ## H2) found for Table of Contents', 'warning');
        return;
      }
      insertSnippetIntoEditor(toc);
      showToast('Hierarchical Table of Contents inserted at cursor', 'success');
    });

    $('#mdCopyHtmlBtn')?.addEventListener('click', async () => {
      const activeTab = window.DocFlow?.UI?.Tabs?.get(window.DocFlow?.UI?.Tabs?.activeId);
      const tabName = (activeTab?.name || '').toLowerCase();
      const fileType = (activeTab?.fileType || activeTab?.type || '').toLowerCase();
      const isMd = tabName.endsWith('.md') || tabName.endsWith('.markdown') || fileType === 'md' || fileType === 'markdown';
      if (!isMd) {
        showToast('Copy HTML is only available for Markdown (.md) files', 'warning');
        return;
      }

      const content = getCodeEditorContent('md');
      if (!content.trim()) {
        showToast('No Markdown content to compile', 'warning');
        return;
      }
      let html = '';
      if (window.marked && typeof window.marked.parse === 'function') {
        html = window.marked.parse(content, { gfm: true, breaks: true });
      } else {
        html = renderBasicMarkdown(content);
      }
      try {
        await navigator.clipboard.writeText(html);
        showToast('Compiled HTML copied to clipboard!', 'success');
      } catch (_) {
        const ta = document.createElement('textarea');
        ta.value = html;
        document.body.appendChild(ta);
        ta.select();
        document.execCommand('copy');
        ta.remove();
        showToast('Compiled HTML copied to clipboard!', 'success');
      }
      window.DocFlow.Editor?.focusEditor?.();
    });

    $('#mdHtmlToMdBtn')?.addEventListener('click', async () => {
      const activeTab = window.DocFlow?.UI?.Tabs?.get(window.DocFlow?.UI?.Tabs?.activeId);
      const tabName = (activeTab?.name || '').toLowerCase();
      const fileType = (activeTab?.fileType || activeTab?.type || '').toLowerCase();
      const isMd = tabName.endsWith('.md') || tabName.endsWith('.markdown') || fileType === 'md' || fileType === 'markdown';
      if (!isMd) {
        showToast('MD to HTML is only available for Markdown (.md) files', 'warning');
        return;
      }

      const content = getCodeEditorContent('md');
      if (!content || !content.trim()) {
        showToast('No Markdown content in editor to convert', 'warning');
        return;
      }

      let html = '';
      if (window.marked && typeof window.marked.parse === 'function') {
        html = window.marked.parse(content, { gfm: true, breaks: true });
      } else {
        html = renderBasicMarkdown(content);
      }

      try {
        await navigator.clipboard.writeText(html);
        showToast('Markdown converted to HTML & copied to clipboard!', 'success');
      } catch (_) {
        const ta = document.createElement('textarea');
        ta.value = html;
        document.body.appendChild(ta);
        ta.select();
        document.execCommand('copy');
        ta.remove();
        showToast('Markdown converted to HTML & copied to clipboard!', 'success');
      }
      window.DocFlow.Editor?.focusEditor?.();
    });

    $('#mdPreviewBtn')?.addEventListener('click', () => openCodePreviewModal('md'));

    // Helper: Structural preservation for HTML Formatting and Minification (Issue 4.b & Issue 2.a)
    // Protects notes, images, shapes, charts, GIFs, tables, links, comments, lines, scripts, styles, pre, code
    function preserveStructuralHtmlBlocks(html) {
      if (!html || typeof html !== 'string') return { html: '', preserved: [], prefix: '___DF_PRESERVED_STRUCT_' };
      const preserved = [];
      const prefix = '___DF_PRESERVED_STRUCT_';

      if (!html.includes('<')) return { html, preserved, prefix };

      let processed = html;

      // 1. Preserve HTML comments (retains comments without stripping)
      processed = processed.replace(/<!--[\s\S]*?-->/g, match => {
        const key = `${prefix}${preserved.length}___`;
        preserved.push(match);
        return key;
      });

      // 2. Preserve scripts, styles, pre, code
      processed = processed.replace(/<(script|style|pre|code)\b[^>]*>[\s\S]*?<\/\1>/gi, match => {
        const key = `${prefix}${preserved.length}___`;
        preserved.push(match);
        return key;
      });

      // 3. Preserve interactive notes (with nested header, body, colors)
      processed = processed.replace(/<div\b[^>]*class="[^"]*(doc-interactive-note|doc-custom-note|onenote-sticky-note|excel-floating-note|doc-note-card)[^"]*"[\s\S]*?<\/div>\s*<\/div>/gi, match => {
        const key = `${prefix}${preserved.length}___`;
        preserved.push(match);
        return key;
      });

      // 4. Preserve shapes and SVG (retains exact viewBox, coordinates and text editor)
      processed = processed.replace(/<div\b[^>]*class="[^"]*doc-shape-container[^"]*"[\s\S]*?<\/div>/gi, match => {
        const key = `${prefix}${preserved.length}___`;
        preserved.push(match);
        return key;
      });
      processed = processed.replace(/<svg\b[^>]*>[\s\S]*?<\/svg>/gi, match => {
        const key = `${prefix}${preserved.length}___`;
        preserved.push(match);
        return key;
      });

      // 5. Preserve charts (retains data-chart-data and rendered SVG/canvas)
      processed = processed.replace(/<div\b[^>]*class="[^"]*(doc-chart-container|chart-render-wrapper)[^"]*"[\s\S]*?<\/div>/gi, match => {
        const key = `${prefix}${preserved.length}___`;
        preserved.push(match);
        return key;
      });

      // 6. Preserve canvas
      processed = processed.replace(/<canvas\b[^>]*>[\s\S]*?<\/canvas>/gi, match => {
        const key = `${prefix}${preserved.length}___`;
        preserved.push(match);
        return key;
      });

      // 7. Preserve images & GIFs (retains full src, base64 data URIs, and styles)
      processed = processed.replace(/<img\b[^>]*>/gi, match => {
        const key = `${prefix}${preserved.length}___`;
        preserved.push(match);
        return key;
      });

      // 8. Preserve horizontal rules and custom lines
      processed = processed.replace(/<hr\b[^>]*>/gi, match => {
        const key = `${prefix}${preserved.length}___`;
        preserved.push(match);
        return key;
      });
      processed = processed.replace(/<div\b[^>]*class="[^"]*doc-custom-line[^"]*"[\s\S]*?<\/div>/gi, match => {
        const key = `${prefix}${preserved.length}___`;
        preserved.push(match);
        return key;
      });

      // 9. Preserve links
      processed = processed.replace(/<a\b[^>]*>[\s\S]*?<\/a>/gi, match => {
        const key = `${prefix}${preserved.length}___`;
        preserved.push(match);
        return key;
      });

      // 10. Preserve comment highlights/spans
      processed = processed.replace(/<(span|mark)\b[^>]*class="[^"]*(df-html-comment|df-comment-highlight)[^"]*"[\s\S]*?<\/\1>/gi, match => {
        const key = `${prefix}${preserved.length}___`;
        preserved.push(match);
        return key;
      });

      return { html: processed, preserved, prefix };
    }

    function restoreStructuralHtmlBlocks(html, preserved, prefix = '___DF_PRESERVED_STRUCT_') {
      if (!html) return '';
      let restored = html;
      preserved.forEach((block, idx) => {
        restored = restored.replace(`${prefix}${idx}___`, () => block);
      });
      return restored;
    }

    // 12. Helper: HTML Beautifier & Formatter (Issue 4.b: Preserves all structural elements)
    function beautifyHtml(html) {
      if (!html || typeof html !== 'string') return '';
      const { html: processed, preserved, prefix } = preserveStructuralHtmlBlocks(html);

      const voidTags = new Set([
        'area', 'base', 'br', 'col', 'embed', 'hr', 'img', 'input',
        'link', 'meta', 'param', 'source', 'track', 'wbr', '!doctype'
      ]);

      let formatted = '';
      let indent = 0;
      const tab = '  ';
      const tokens = processed.replace(/>\s*</g, '><').match(/(<[^>]+>|[^<]+)/g) || [];

      for (let i = 0; i < tokens.length; i++) {
        let token = tokens[i].trim();
        if (!token) continue;

        if (token.startsWith('<!--')) {
          formatted += tab.repeat(indent) + token + '\n';
          continue;
        }

        if (token.startsWith('</')) {
          indent = Math.max(0, indent - 1);
          formatted += tab.repeat(indent) + token + '\n';
          continue;
        }

        if (token.startsWith('<')) {
          const tagMatch = token.match(/^<([a-zA-Z0-9\-!]+)/);
          const tagName = tagMatch ? tagMatch[1].toLowerCase() : '';
          const isSelfClosing = token.endsWith('/>') || voidTags.has(tagName) || token.startsWith('<!');

          const nextToken = (i + 1 < tokens.length) ? tokens[i + 1].trim() : '';
          const afterNextToken = (i + 2 < tokens.length) ? tokens[i + 2].trim() : '';

          if (!isSelfClosing && !nextToken.startsWith('<') && afterNextToken.toLowerCase() === `</${tagName}>`) {
            formatted += tab.repeat(indent) + token + nextToken + afterNextToken + '\n';
            i += 2;
            continue;
          }

          formatted += tab.repeat(indent) + token + '\n';
          if (!isSelfClosing) indent++;
        } else {
          formatted += tab.repeat(indent) + token + '\n';
        }
      }

      const result = formatted.trim();
      return restoreStructuralHtmlBlocks(result, preserved, prefix);
    }

    // Helper: HTML Minifier (Issue 4.b: Preserves all structural elements and comments)
    function minifyHtml(html) {
      if (!html) return '';
      const { html: processed, preserved, prefix } = preserveStructuralHtmlBlocks(html);

      let minified = processed
        .replace(/\s+/g, ' ')
        .replace(/>\s+</g, '><')
        .trim();

      return restoreStructuralHtmlBlocks(minified, preserved, prefix);
    }

    // Hook up PPT Add Text Box Button (Issue 1.a)
    $('#pptAddTextBoxBtn')?.addEventListener('click', () => {
      if (!requirePptxExtensionAction()) return;
      const slides = Array.from(document.querySelectorAll('#editor .pptx-slide-wrapper'));
      const curSlide = slides[currentActiveSlideIndex] || slides[0] || document.querySelector('#editor .pptx-slide-card');
      if (curSlide) {
        const card = curSlide.classList.contains('pptx-slide-card') ? curSlide : curSlide.querySelector('.pptx-slide-card');
        if (card) {
          handleSlideAction({ dataset: { action: 'textbox' } }, curSlide, card);
        }
      } else {
        showToast('Open a presentation slide first', 'info');
      }
    });

    // 13. Dedicated HTML Ribbon Panel Controls (Issue 4)
    $('#htmlFormatMenuBtn')?.addEventListener('click', e => {
      e.stopPropagation();
      const pop = $('#htmlFormatPopover');
      const btn = $('#htmlFormatMenuBtn');
      if (pop && btn) window.DocFlow.UI.positionPopover(btn, pop);
    });

    $$('#htmlFormatPopover .spacing-opt-item[data-html-action]').forEach(item => {
      item.addEventListener('click', () => {
        const action = item.dataset.htmlAction;
        $('#htmlFormatPopover')?.classList.remove('show');
        switch (action) {
          case 'boilerplate':
            insertSnippetIntoEditor(`<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Document</title>
  <style>
    body { font-family: system-ui, -apple-system, sans-serif; padding: 24px; line-height: 1.6; color: #1e293b; background: #ffffff; }
    h1 { color: #0284c7; margin-bottom: 12px; }
    button { background: #0284c7; color: #fff; border: none; padding: 8px 16px; border-radius: 6px; cursor: pointer; font-weight: 600; }
    button:hover { background: #0369a1; }
  </style>
</head>
<body>
  <h1>Hello, World!</h1>
  <p>Single-file HTML, CSS, and JS ready for live preview.</p>
  <button onclick="alert('JavaScript is running!')">Click Me</button>
  <script>
    console.log('Document loaded successfully');
  </script>
</body>
</html>\n`);
            showToast('HTML5 Boilerplate template inserted', 'success');
            break;
          case 'meta-tags':
            insertSnippetIntoEditor(`  <meta charset="UTF-8">\n  <meta name="viewport" content="width=device-width, initial-scale=1.0">\n  <meta name="description" content="Web page description">\n  <meta name="keywords" content="html, css, javascript">\n  <meta property="og:title" content="Page Title">\n`);
            showToast('SEO & Social meta tags inserted', 'info');
            break;
          case 'css-layout':
            insertSnippetIntoEditor(`  <style>
    .layout-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(260px, 1fr)); gap: 20px; margin: 20px 0; }
    .layout-card { background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 18px; box-shadow: 0 1px 3px rgba(0,0,0,0.06); }
  </style>
  <div class="layout-grid">
    <div class="layout-card"><h3>Card 1</h3><p>Content goes here...</p></div>
    <div class="layout-card"><h3>Card 2</h3><p>Content goes here...</p></div>
  </div>\n`);
            showToast('Flex/Grid responsive layout inserted', 'info');
            break;
          case 'media-embed':
            insertSnippetIntoEditor(`  <div class="responsive-media" style="position:relative;padding-bottom:56.25%;height:0;overflow:hidden;border-radius:8px;margin:16px 0;">\n    <iframe src="https://www.youtube.com/embed/dQw4w9WgXcQ" style="position:absolute;top:0;left:0;width:100%;height:100%;border:0;" allowfullscreen></iframe>\n  </div>\n`);
            showToast('Responsive media embed container inserted', 'info');
            break;
          case 'h1': insertSnippetIntoEditor('<h1>Main Heading</h1>\n'); break;
          case 'h2': insertSnippetIntoEditor('<h2>Sub Heading</h2>\n'); break;
          case 'h3': insertSnippetIntoEditor('<h3>Section Heading</h3>\n'); break;
          case 'h4': insertSnippetIntoEditor('<h4>Sub-section Heading</h4>\n'); break;
          case 'p': insertSnippetIntoEditor('<p>Paragraph text goes here...</p>\n'); break;
          case 'span': insertSnippetIntoEditor('<span>Inline text</span>'); break;
          case 'strong': insertSnippetIntoEditor('<strong>Bold text</strong>'); break;
          case 'em': insertSnippetIntoEditor('<em>Emphasis text</em>'); break;
          case 'mark': insertSnippetIntoEditor('<mark>Highlighted text</mark>'); break;
          case 'blockquote': insertSnippetIntoEditor('<blockquote>\n  <p>Quote text goes here...</p>\n</blockquote>\n'); break;
          case 'div': insertSnippetIntoEditor('<div class="container">\n  \n</div>\n'); break;
          case 'section': insertSnippetIntoEditor('<section>\n  <h2>Section Title</h2>\n  <p>Content goes here...</p>\n</section>\n'); break;
          case 'article': insertSnippetIntoEditor('<article>\n  <h2>Article Title</h2>\n  <p>Article content goes here...</p>\n</article>\n'); break;
          case 'header': insertSnippetIntoEditor('<header>\n  <h1>Website Header</h1>\n</header>\n'); break;
          case 'footer': insertSnippetIntoEditor('<footer>\n  <p>&copy; 2026 All Rights Reserved</p>\n</footer>\n'); break;
          case 'nav': insertSnippetIntoEditor('<nav>\n  <ul>\n    <li><a href="#home">Home</a></li>\n    <li><a href="#about">About</a></li>\n  </ul>\n</nav>\n'); break;
          case 'main': insertSnippetIntoEditor('<main>\n  <h1>Main Content Area</h1>\n  <p>Primary page content...</p>\n</main>\n'); break;
          case 'code': insertSnippetIntoEditor('<pre><code>// Code snippet goes here</code></pre>\n'); break;
          case 'input': insertSnippetIntoEditor('<input type="text" placeholder="Enter text..." />\n'); break;
          case 'button': insertSnippetIntoEditor('<button type="button">Click Me</button>\n'); break;
          case 'form': insertSnippetIntoEditor('<form action="#" method="post">\n  <label>Name: <input type="text" name="name" /></label>\n  <button type="submit">Submit</button>\n</form>\n'); break;
          case 'textarea': insertSnippetIntoEditor('<textarea rows="4" cols="50" placeholder="Enter multi-line text..."></textarea>\n'); break;
          case 'select': insertSnippetIntoEditor('<select name="choice">\n  <option value="1">Option 1</option>\n  <option value="2">Option 2</option>\n</select>\n'); break;
          case 'label': insertSnippetIntoEditor('<label for="field">Label: </label>\n'); break;
          case 'table': insertSnippetIntoEditor('<table>\n  <thead>\n    <tr><th>Header 1</th><th>Header 2</th></tr>\n  </thead>\n  <tbody>\n    <tr><td>Cell 1</td><td>Cell 2</td></tr>\n  </tbody>\n</table>\n'); break;
          case 'link': insertSnippetIntoEditor('<a href="https://example.com" target="_blank">Link Text</a>'); break;
          case 'image': insertSnippetIntoEditor('<img src="https://images.unsplash.com/photo-1579783902614-a3fb3927b675?w=500" alt="Sample Image" />\n'); break;
          case 'video': insertSnippetIntoEditor('<video controls width="100%">\n  <source src="movie.mp4" type="video/mp4">\n  Your browser does not support the video tag.\n</video>\n'); break;
          case 'audio': insertSnippetIntoEditor('<audio controls>\n  <source src="audio.mp3" type="audio/mpeg">\n  Your browser does not support the audio element.\n</audio>\n'); break;
          case 'ul': insertSnippetIntoEditor('<ul>\n  <li>Item 1</li>\n  <li>Item 2</li>\n</ul>\n'); break;
          case 'ol': insertSnippetIntoEditor('<ol>\n  <li>First step</li>\n  <li>Second step</li>\n</ol>\n'); break;
          case 'h5': insertSnippetIntoEditor('<h5>Minor Heading</h5>\n'); break;
          case 'h6': insertSnippetIntoEditor('<h6>Sub-minor Heading</h6>\n'); break;
          case 'kbd': insertSnippetIntoEditor('<kbd>Ctrl</kbd>'); break;
          case 'time': insertSnippetIntoEditor('<time datetime="2026-10-14">October 14, 2026</time>'); break;
          case 'details': insertSnippetIntoEditor('<details>\n  <summary>Click to view details</summary>\n  <p>Expanded details content goes here...</p>\n</details>\n'); break;
          case 'dialog': insertSnippetIntoEditor('<dialog id="sampleDialog">\n  <h2>Dialog Title</h2>\n  <p>Native modal dialog content.</p>\n  <button onclick="this.closest(\'dialog\').close()">Close</button>\n</dialog>\n'); break;
          case 'figure': insertSnippetIntoEditor('<figure>\n  <img src="https://images.unsplash.com/photo-1579783902614-a3fb3927b675?w=500" alt="Illustration" />\n  <figcaption>Caption describing the figure.</figcaption>\n</figure>\n'); break;
          case 'hr': insertSnippetIntoEditor('<hr />\n'); break;
          case 'progress': insertSnippetIntoEditor('<progress value="70" max="100">70%</progress>\n'); break;
          case 'datalist': insertSnippetIntoEditor('<input list="fruitOptions" placeholder="Choose a fruit..." />\n<datalist id="fruitOptions">\n  <option value="Apple">\n  <option value="Banana">\n  <option value="Cherry">\n</datalist>\n'); break;
        }
      });
    });

    // Unique HTML Productivity Tools (Issue 4.a & 4.b: Works only for .html documents & preserves all structural elements)
    $('#htmlFormatBtn')?.addEventListener('click', () => {
      const ed = $('#editor');
      const activeTab = window.DocFlow?.getActiveTab?.() || window.DocFlow?.Tabs?.getActive?.() || window.DocFlow?.UI?.Tabs?.get(window.DocFlow?.UI?.Tabs?.activeId);
      const isHtml = (activeTab && (
        (activeTab.name || '').toLowerCase().endsWith('.html') ||
        (activeTab.name || '').toLowerCase().endsWith('.htm') ||
        (activeTab.fileType || '').toLowerCase() === 'html'
      )) || !!ed?.querySelector('pre.html-code-view');

      if (!isHtml) {
        showToast('Format HTML is only available for HTML (.html) documents', 'warning');
        return;
      }

      if (!ed) return;
      window.DocFlow.Editor?.saveSnapshot?.();
      const pre = ed.querySelector('pre.html-code-view');

      if (pre) {
        const raw = pre.textContent || '';
        if (raw.trim()) {
          pre.textContent = beautifyHtml(raw);
          window.DocFlow.Editor?.notifyChange?.();
          window.DocFlow.Editor?.saveSnapshot?.();
          showToast('HTML formatted with clean tag indentation', 'success');
        }
      } else {
        const raw = ed.innerHTML || '';
        if (raw.trim()) {
          ed.innerHTML = beautifyHtml(raw);
          window.DocFlow.ImageManager?.refreshElementListeners?.();
          window.DocFlow.ImageManager?.initImageManager?.();
          ed.querySelectorAll('.doc-chart-container').forEach(c => {
            window.DocFlow.ImageManager?.attachShapeListeners?.(c);
          });
          ed.querySelectorAll('.doc-shape-container').forEach(s => {
            window.DocFlow.ImageManager?.attachShapeListeners?.(s);
          });
          ed.querySelectorAll('.doc-interactive-note, .doc-custom-note, .onenote-sticky-note, .excel-floating-note, .doc-note-card, hr, .doc-custom-line').forEach(n => {
            window.DocFlow.ImageManager?.attachLineListeners?.(n);
          });
          window.DocFlow.Editor?.notifyChange?.();
          window.DocFlow.Editor?.saveSnapshot?.();
          showToast('HTML formatted with clean tag indentation', 'success');
        }
      }
    });

    $('#htmlMinifyBtn')?.addEventListener('click', () => {
      const ed = $('#editor');
      const activeTab = window.DocFlow?.getActiveTab?.() || window.DocFlow?.Tabs?.getActive?.() || window.DocFlow?.UI?.Tabs?.get(window.DocFlow?.UI?.Tabs?.activeId);
      const isHtml = (activeTab && (
        (activeTab.name || '').toLowerCase().endsWith('.html') ||
        (activeTab.name || '').toLowerCase().endsWith('.htm') ||
        (activeTab.fileType || '').toLowerCase() === 'html'
      )) || !!ed?.querySelector('pre.html-code-view');

      if (!isHtml) {
        showToast('Minify HTML is only available for HTML (.html) documents', 'warning');
        return;
      }

      if (!ed) return;
      window.DocFlow.Editor?.saveSnapshot?.();
      const pre = ed.querySelector('pre.html-code-view');

      if (pre) {
        const raw = pre.textContent || '';
        if (raw.trim()) {
          pre.textContent = minifyHtml(raw);
          window.DocFlow.Editor?.notifyChange?.();
          window.DocFlow.Editor?.saveSnapshot?.();
          showToast('HTML code minified safely', 'success');
        }
      } else {
        const raw = ed.innerHTML || '';
        if (raw.trim()) {
          ed.innerHTML = minifyHtml(raw);
          window.DocFlow.ImageManager?.refreshElementListeners?.();
          window.DocFlow.ImageManager?.initImageManager?.();
          ed.querySelectorAll('.doc-chart-container').forEach(c => {
            window.DocFlow.ImageManager?.attachShapeListeners?.(c);
          });
          ed.querySelectorAll('.doc-shape-container').forEach(s => {
            window.DocFlow.ImageManager?.attachShapeListeners?.(s);
          });
          ed.querySelectorAll('.doc-interactive-note, .doc-custom-note, .onenote-sticky-note, .excel-floating-note, .doc-note-card, hr, .doc-custom-line').forEach(n => {
            window.DocFlow.ImageManager?.attachLineListeners?.(n);
          });
          window.DocFlow.Editor?.notifyChange?.();
          window.DocFlow.Editor?.saveSnapshot?.();
          showToast('HTML code minified safely', 'success');
        }
      }
    });

    function inspectHtmlDom() {
      const activeTab = window.DocFlow?.UI?.Tabs?.get(window.DocFlow?.UI?.Tabs?.activeId);
      const tabName = (activeTab?.name || '').toLowerCase();
      const fileType = (activeTab?.fileType || activeTab?.type || '').toLowerCase();
      const isHtml = tabName.endsWith('.html') || tabName.endsWith('.htm') || fileType === 'html';
      if (!isHtml) {
        showToast('DOM Inspector is only available for HTML (.html) files', 'warning');
        return;
      }

      const content = getCodeEditorContent('html');
      if (!content.trim()) {
        showToast('No HTML code in editor to inspect', 'warning');
        return;
      }
      const parser = new DOMParser();
      const doc = parser.parseFromString(content, 'text/html');
      const allElements = doc.querySelectorAll('*');
      const headings = doc.querySelectorAll('h1, h2, h3, h4, h5, h6').length;
      const links = doc.querySelectorAll('a').length;
      const images = doc.querySelectorAll('img').length;
      const forms = doc.querySelectorAll('form').length;
      const scripts = doc.querySelectorAll('script').length;
      const styles = doc.querySelectorAll('style, link[rel="stylesheet"]').length;

      let maxDepth = 0;
      function calcDepth(el, depth) {
        if (depth > maxDepth) maxDepth = depth;
        if (el.children) {
          Array.from(el.children).forEach(c => calcDepth(c, depth + 1));
        }
      }
      calcDepth(doc.documentElement, 1);

      const overview = $('#htmlDomInspectorOverview');
      if (overview) {
        overview.innerHTML = `
          <div style="display:flex;flex-wrap:wrap;gap:8px;font-size:11.5px;">
            <span style="background:var(--bg-tertiary);border:1px solid var(--border);border-radius:4px;padding:4px 8px;font-weight:600;"><i class="fas fa-cubes" style="color:#06b6d4;"></i> Total Elements: <strong>${allElements.length}</strong></span>
            <span style="background:var(--bg-tertiary);border:1px solid var(--border);border-radius:4px;padding:4px 8px;font-weight:600;"><i class="fas fa-layer-group" style="color:#8b5cf6;"></i> Max Depth: <strong>${maxDepth}</strong></span>
            <span style="background:var(--bg-tertiary);border:1px solid var(--border);border-radius:4px;padding:4px 8px;font-weight:600;"><i class="fas fa-heading" style="color:#3b82f6;"></i> Headings: <strong>${headings}</strong></span>
            <span style="background:var(--bg-tertiary);border:1px solid var(--border);border-radius:4px;padding:4px 8px;font-weight:600;"><i class="fas fa-link" style="color:#10b981;"></i> Links: <strong>${links}</strong></span>
            <span style="background:var(--bg-tertiary);border:1px solid var(--border);border-radius:4px;padding:4px 8px;font-weight:600;"><i class="fas fa-image" style="color:#ec4899;"></i> Images: <strong>${images}</strong></span>
            <span style="background:var(--bg-tertiary);border:1px solid var(--border);border-radius:4px;padding:4px 8px;font-weight:600;"><i class="fas fa-code" style="color:#f59e0b;"></i> Scripts/Styles: <strong>${scripts + styles}</strong></span>
          </div>
        `;
      }

      const tree = $('#htmlDomInspectorTree');
      if (tree) {
        function buildTree(node, depth = 0) {
          if (!node || node.nodeType !== 1) return '';
          const tag = node.tagName.toLowerCase();
          const id = node.id ? `<span style="color:#f59e0b;">#${escHtml(node.id)}</span>` : '';
          const classes = node.className && typeof node.className === 'string'
            ? node.className.trim().split(/\s+/).filter(Boolean).slice(0, 3).map(c => `<span style="color:#8b5cf6;">.${escHtml(c)}</span>`).join('')
            : '';
          const childCount = node.children.length;
          const textSnippet = childCount === 0 && node.textContent.trim()
            ? ` <span style="color:var(--text-muted);font-style:italic;">"${escHtml(node.textContent.trim().substring(0, 35))}"</span>`
            : '';

          const indent = depth * 16;
          let html = `
            <div style="padding:2px 0 2px ${indent}px;border-left:1px dotted var(--border);margin-left:4px;">
              <span style="color:#0284c7;font-weight:600;">&lt;${tag}</span>${id}${classes}<span style="color:#0284c7;font-weight:600;">&gt;</span>${textSnippet}
              ${childCount > 0 ? `<span style="font-size:10px;color:var(--text-muted);margin-left:6px;">(${childCount} child${childCount > 1 ? 'ren' : ''})</span>` : ''}
            </div>
          `;

          Array.from(node.children).forEach(child => {
            html += buildTree(child, depth + 1);
          });
          return html;
        }

        tree.innerHTML = buildTree(doc.documentElement) || '<div style="color:var(--text-muted);">Empty DOM</div>';
      }

      window.DocFlow.UI?.openModal?.('#htmlDomInspectorModal');
    }

    window.DocFlow.inspectHtmlDom = inspectHtmlDom;

    $('#htmlInspectorBtn')?.addEventListener('click', inspectHtmlDom);
    $('#htmlDomInspectorRefreshBtn')?.addEventListener('click', inspectHtmlDom);
    $('#htmlDomInspectorCloseBtn')?.addEventListener('click', () => {
      window.DocFlow.UI?.closeModal?.('#htmlDomInspectorModal');
      window.DocFlow.Editor?.focusEditor?.();
    });
    $('#htmlDomInspectorDoneBtn')?.addEventListener('click', () => {
      window.DocFlow.UI?.closeModal?.('#htmlDomInspectorModal');
      window.DocFlow.Editor?.focusEditor?.();
    });

    $('#htmlValidateBtn')?.addEventListener('click', () => {
      const content = getCodeEditorContent('html');
      if (!content.trim()) {
        showToast('No HTML code to validate', 'warning');
        return;
      }
      const parser = new DOMParser();
      const doc = parser.parseFromString(content, 'text/html');
      const parserErrors = doc.querySelectorAll('parsererror');
      if (parserErrors.length > 0) {
        showToast(`HTML syntax error: ${parserErrors[0].textContent.trim().substring(0, 80)}`, 'error');
      } else {
        const tagCount = (content.match(/<[a-zA-Z0-9\-]+/g) || []).length;
        showToast(`HTML syntax valid! Clean structure with ${tagCount} tags detected.`, 'success');
      }
    });

    // In-Container HTML Entities & Special Characters Modal (Bug 4)
    const HTML_ENTITIES_DATA = [
      { name: 'Copyright', code: '&copy;', char: '©', cat: 'symbols' },
      { name: 'Registered', code: '&reg;', char: '®', cat: 'symbols' },
      { name: 'Trademark', code: '&trade;', char: '™', cat: 'symbols' },
      { name: 'Section', code: '&sect;', char: '§', cat: 'symbols' },
      { name: 'Paragraph', code: '&para;', char: '¶', cat: 'symbols' },
      { name: 'Dagger', code: '&dagger;', char: '†', cat: 'symbols' },
      { name: 'Double Dagger', code: '&Dagger;', char: '‡', cat: 'symbols' },
      { name: 'Per Mille', code: '&permil;', char: '‰', cat: 'symbols' },
      { name: 'Spade Suit', code: '&spades;', char: '♠', cat: 'symbols' },
      { name: 'Club Suit', code: '&clubs;', char: '♣', cat: 'symbols' },
      { name: 'Heart Suit', code: '&hearts;', char: '♥', cat: 'symbols' },
      { name: 'Diamond Suit', code: '&diams;', char: '♦', cat: 'symbols' },
      { name: 'Checkmark', code: '&#10003;', char: '✓', cat: 'symbols' },
      { name: 'Cross Mark', code: '&#10007;', char: '✗', cat: 'symbols' },

      { name: 'Euro Sign', code: '&euro;', char: '€', cat: 'currency' },
      { name: 'Pound Sterling', code: '&pound;', char: '£', cat: 'currency' },
      { name: 'Yen Sign', code: '&yen;', char: '¥', cat: 'currency' },
      { name: 'Cent Sign', code: '&cent;', char: '¢', cat: 'currency' },
      { name: 'Indian Rupee', code: '&#8377;', char: '₹', cat: 'currency' },
      { name: 'Currency Sign', code: '&curren;', char: '¤', cat: 'currency' },
      { name: 'Florin', code: '&fnof;', char: 'ƒ', cat: 'currency' },

      { name: 'Left Arrow', code: '&larr;', char: '←', cat: 'arrows' },
      { name: 'Right Arrow', code: '&rarr;', char: '→', cat: 'arrows' },
      { name: 'Up Arrow', code: '&uarr;', char: '↑', cat: 'arrows' },
      { name: 'Down Arrow', code: '&darr;', char: '↓', cat: 'arrows' },
      { name: 'Left-Right Arrow', code: '&harr;', char: '↔', cat: 'arrows' },
      { name: 'Return Arrow', code: '&crarr;', char: '↵', cat: 'arrows' },
      { name: 'Double Left Arrow', code: '&lArr;', char: '⇐', cat: 'arrows' },
      { name: 'Double Right Arrow', code: '&rArr;', char: '⇒', cat: 'arrows' },
      { name: 'Double Up Arrow', code: '&uArr;', char: '⇑', cat: 'arrows' },
      { name: 'Double Down Arrow', code: '&dArr;', char: '⇓', cat: 'arrows' },
      { name: 'Double Left-Right', code: '&hArr;', char: '⇔', cat: 'arrows' },

      { name: 'Plus-Minus', code: '&plusmn;', char: '±', cat: 'math' },
      { name: 'Multiplication', code: '&times;', char: '×', cat: 'math' },
      { name: 'Division', code: '&divide;', char: '÷', cat: 'math' },
      { name: 'Less-than or Equal', code: '&le;', char: '≤', cat: 'math' },
      { name: 'Greater-than or Equal', code: '&ge;', char: '≥', cat: 'math' },
      { name: 'Not Equal', code: '&ne;', char: '≠', cat: 'math' },
      { name: 'Identical To', code: '&equiv;', char: '≡', cat: 'math' },
      { name: 'Almost Equal To', code: '&asymp;', char: '≈', cat: 'math' },
      { name: 'Square Root', code: '&radic;', char: '√', cat: 'math' },
      { name: 'Infinity', code: '&infin;', char: '∞', cat: 'math' },
      { name: 'Summation', code: '&sum;', char: '∑', cat: 'math' },
      { name: 'Product', code: '&prod;', char: '∏', cat: 'math' },
      { name: 'Integral', code: '&int;', char: '∫', cat: 'math' },
      { name: 'Degree', code: '&deg;', char: '°', cat: 'math' },

      { name: 'Em Dash', code: '&mdash;', char: '—', cat: 'punctuation' },
      { name: 'En Dash', code: '&ndash;', char: '–', cat: 'punctuation' },
      { name: 'Bullet Point', code: '&bull;', char: '•', cat: 'punctuation' },
      { name: 'Horizontal Ellipsis', code: '&hellip;', char: '…', cat: 'punctuation' },
      { name: 'Left Single Quote', code: '&lsquo;', char: '‘', cat: 'punctuation' },
      { name: 'Right Single Quote', code: '&rsquo;', char: '’', cat: 'punctuation' },
      { name: 'Left Double Quote', code: '&ldquo;', char: '“', cat: 'punctuation' },
      { name: 'Right Double Quote', code: '&rdquo;', char: '”', cat: 'punctuation' },
      { name: 'Left Guils', code: '&laquo;', char: '«', cat: 'punctuation' },
      { name: 'Right Guils', code: '&raquo;', char: '»', cat: 'punctuation' },

      { name: 'Alpha', code: '&alpha;', char: 'α', cat: 'greek' },
      { name: 'Beta', code: '&beta;', char: 'β', cat: 'greek' },
      { name: 'Gamma', code: '&gamma;', char: 'γ', cat: 'greek' },
      { name: 'Delta', code: '&delta;', char: 'δ', cat: 'greek' },
      { name: 'Theta', code: '&theta;', char: 'θ', cat: 'greek' },
      { name: 'Lambda', code: '&lambda;', char: 'λ', cat: 'greek' },
      { name: 'Pi', code: '&pi;', char: 'π', cat: 'greek' },
      { name: 'Omega', code: '&omega;', char: 'ω', cat: 'greek' },
      { name: 'Delta Capital', code: '&Delta;', char: 'Δ', cat: 'greek' },
      { name: 'Omega Capital', code: '&Omega;', char: 'Ω', cat: 'greek' }
    ];

    let activeEntityCategory = 'all';

    function renderHtmlEntitiesGrid(filterText = '', category = 'all') {
      const container = $('#htmlEntitiesGridContainer');
      if (!container) return;

      const q = filterText.toLowerCase().trim();
      const filtered = HTML_ENTITIES_DATA.filter(e => {
        const matchesCat = category === 'all' || e.cat === category;
        const matchesQuery = !q || e.name.toLowerCase().includes(q) || e.code.toLowerCase().includes(q) || e.char.includes(q);
        return matchesCat && matchesQuery;
      });

      if (filtered.length === 0) {
        container.innerHTML = '<div style="grid-column:1/-1;padding:32px;text-align:center;color:var(--text-muted);font-size:12.5px;">No entities matching search filter</div>';
        return;
      }

      container.innerHTML = filtered.map(e => `
        <div class="html-entity-card" data-code="${escHtml(e.code)}" data-char="${escHtml(e.char)}" title="${escHtml(e.name)} (${escHtml(e.code)})">
          <div class="html-entity-char">${escHtml(e.char)}</div>
          <div class="html-entity-code">${escHtml(e.code)}</div>
          <div class="html-entity-name">${escHtml(e.name)}</div>
        </div>
      `).join('');

      container.querySelectorAll('.html-entity-card').forEach(card => {
        card.onclick = () => {
          const code = card.dataset.code;
          const char = card.dataset.char;
          insertSnippetIntoEditor(code);
          window.DocFlow.UI?.closeModal?.('#htmlEntitiesModal');
          showToast(`Inserted entity ${code} (${char})`, 'info');
        };
      });
    }

    $('#htmlEntitiesBtn')?.addEventListener('click', () => {
      const searchInput = $('#htmlEntitySearchInput');
      if (searchInput) searchInput.value = '';
      activeEntityCategory = 'all';
      $$('#htmlEntityCategoryPills button').forEach(b => b.classList.toggle('active', b.dataset.cat === 'all'));
      renderHtmlEntitiesGrid('', 'all');
      window.DocFlow.UI?.openModal?.('#htmlEntitiesModal');
      setTimeout(() => $('#htmlEntitySearchInput')?.focus(), 50);
    });

    $('#htmlEntitySearchInput')?.addEventListener('input', e => {
      renderHtmlEntitiesGrid(e.target.value, activeEntityCategory);
    });

    $$('#htmlEntityCategoryPills button').forEach(pill => {
      pill.addEventListener('click', () => {
        $$('#htmlEntityCategoryPills button').forEach(b => b.classList.remove('active'));
        pill.classList.add('active');
        activeEntityCategory = pill.dataset.cat;
        renderHtmlEntitiesGrid($('#htmlEntitySearchInput')?.value || '', activeEntityCategory);
      });
    });

    $('#htmlEntitiesCloseBtn')?.addEventListener('click', () => window.DocFlow.UI?.closeModal?.('#htmlEntitiesModal'));
    $('#htmlEntitiesCancelBtn')?.addEventListener('click', () => window.DocFlow.UI?.closeModal?.('#htmlEntitiesModal'));

    // Problem 3: Robust HTML, CSS, and JS Comment / Uncomment Toggle
    $('#htmlCommentBtn')?.addEventListener('mousedown', e => {
      e.preventDefault(); // Retain editor focus & cursor/selection position
    });

    $('#htmlCommentBtn')?.addEventListener('click', () => {
      const ed = $('#editor');
      if (!ed) return;

      const activeTab = window.DocFlow?.getActiveTab?.() || window.DocFlow?.Tabs?.getActive?.();
      const isHtmlDoc = (activeTab?.fileType || '').toUpperCase() === 'HTML' ||
        (activeTab?.name || '').toLowerCase().endsWith('.html') ||
        (activeTab?.name || '').toLowerCase().endsWith('.htm') ||
        !!ed.querySelector('pre.html-code-view') ||
        document.querySelector('.ribbon-tab-btn[data-tab="html"]')?.classList.contains('active');

      if (!isHtmlDoc) {
        showToast('Comment is only available in HTML documents', 'warning');
        return;
      }

      window.DocFlow.Editor?.saveSnapshot?.();

      const pre = ed.querySelector('pre.html-code-view');

      // Mode A: WYSIWYG Formatted HTML Mode (NO pre.html-code-view)
      // Preserves 100% of document formatting without breaking DOM structures, tables, headings, or paragraph tags
      if (!pre) {
        const sel = window.getSelection();
        if (!sel || !sel.rangeCount || !ed.contains(sel.anchorNode)) {
          showToast('Click or select text in the HTML document to comment', 'info');
          return;
        }

        let node = sel.anchorNode;
        if (node.nodeType === Node.TEXT_NODE) node = node.parentElement;

        // Check if cursor/selection is inside an existing HTML comment wrapper or block
        const existingInlineComment = node.closest('.df-html-comment');
        const existingBlockComment = node.closest('.df-html-comment-block');

        if (existingInlineComment) {
          // Uncomment inline comment cleanly without disturbing inner nodes or formatting
          const parent = existingInlineComment.parentNode;
          while (existingInlineComment.firstChild) {
            parent.insertBefore(existingInlineComment.firstChild, existingInlineComment);
          }
          existingInlineComment.remove();
          window.DocFlow.Editor?.notifyChange?.();
          showToast('HTML Comment removed', 'info');
          return;
        }

        if (existingBlockComment) {
          // Uncomment block comment cleanly by removing comment class & attribute
          existingBlockComment.classList.remove('df-html-comment-block');
          existingBlockComment.removeAttribute('data-df-comment');
          window.DocFlow.Editor?.notifyChange?.();
          showToast('HTML Comment removed from line', 'info');
          return;
        }

        const range = sel.getRangeAt(0);
        if (range.collapsed) {
          // Caret is on a line without selection: comment current block element cleanly without changing layout
          const block = node.closest('p, h1, h2, h3, h4, h5, h6, li, tr, th, td, blockquote, pre, div') || node;
          if (block && block !== ed) {
            block.classList.add('df-html-comment-block');
            block.setAttribute('data-df-comment', 'true');
            window.DocFlow.Editor?.notifyChange?.();
            showToast('HTML Comment applied to line without altering formatting', 'success');
            return;
          }
        }

        // Selected range: wrap cleanly inside a comment span if valid, otherwise toggle on enclosing block
        try {
          const span = document.createElement('span');
          span.className = 'df-html-comment';
          span.setAttribute('data-df-comment', 'true');
          range.surroundContents(span);
          window.DocFlow.Editor?.notifyChange?.();
          showToast('HTML Comment applied without altering formatting', 'success');
        } catch (err) {
          const block = node.closest('p, h1, h2, h3, h4, h5, h6, li, tr, th, td, blockquote, pre, div') || node;
          if (block && block !== ed) {
            block.classList.add('df-html-comment-block');
            block.setAttribute('data-df-comment', 'true');
            window.DocFlow.Editor?.notifyChange?.();
            showToast('HTML Comment applied to block without altering formatting', 'success');
          } else {
            showToast('Select text within a block to comment', 'warning');
          }
        }
        return;
      }

      // Mode B: Code View Mode (inside pre.html-code-view)
      const target = pre;
      const fullText = target.textContent || '';

      // Helper to compute character offset inside target
      function getOffset(node, offset) {
        if (!node) return 0;
        const treeWalker = document.createTreeWalker(target, NodeFilter.SHOW_TEXT);
        let charCount = 0;
        while (treeWalker.nextNode()) {
          const curr = treeWalker.currentNode;
          if (curr === node) {
            return charCount + Math.min(offset, curr.nodeValue.length);
          }
          charCount += curr.nodeValue.length;
        }
        return charCount;
      }

      const sel = window.getSelection();
      let hasSel = sel && sel.rangeCount > 0 && target.contains(sel.anchorNode);
      let selStart = 0;
      let selEnd = 0;
      let isCollapsed = true;

      if (hasSel) {
        const off1 = getOffset(sel.anchorNode, sel.anchorOffset);
        const off2 = getOffset(sel.focusNode, sel.focusOffset);
        selStart = Math.min(off1, off2);
        selEnd = Math.max(off1, off2);
        isCollapsed = sel.isCollapsed || (selStart === selEnd);
      } else {
        selStart = fullText.length;
        selEnd = fullText.length;
        isCollapsed = true;
      }

      let replaceStart = 0;
      let replaceEnd = 0;
      let textToToggle = '';

      if (isCollapsed) {
        // Expand to current line bounds
        replaceStart = fullText.lastIndexOf('\n', selStart - 1) + 1;
        let nextNl = fullText.indexOf('\n', selStart);
        replaceEnd = nextNl === -1 ? fullText.length : nextNl;
        textToToggle = fullText.substring(replaceStart, replaceEnd);
      } else {
        replaceStart = selStart;
        replaceEnd = selEnd;
        textToToggle = fullText.substring(replaceStart, replaceEnd);
      }

      // Check language context at toggle location (<style> = CSS, <script> = JS, otherwise HTML)
      const textBefore = fullText.substring(0, replaceStart);
      const lastStyleOpen = textBefore.lastIndexOf('<style');
      const lastStyleClose = textBefore.lastIndexOf('</style>');
      const isCss = lastStyleOpen !== -1 && lastStyleOpen > lastStyleClose;

      const lastScriptOpen = textBefore.lastIndexOf('<script');
      const lastScriptClose = textBefore.lastIndexOf('</script>');
      const isJs = lastScriptOpen !== -1 && lastScriptOpen > lastScriptClose;

      let toggled = '';
      const trimmed = textToToggle.trim();

      if (isCss) {
        // CSS Comment Toggle (/* ... */)
        if (/^\/\*[\s\S]*\*\/$/.test(trimmed)) {
          toggled = textToToggle.replace(/^(\s*)\/\*\s?([\s\S]*?)\s?\*\/(\s*)$/, '$1$2$3');
        } else {
          toggled = textToToggle.replace(/^(\s*)([\s\S]*?)(\s*)$/, '$1/* $2 */$3');
        }
      } else if (isJs) {
        // JS Comment Toggle (// or /* ... */)
        if (textToToggle.includes('\n')) {
          const lines = textToToggle.split('\n');
          const allCommented = lines.every(l => !l.trim() || l.trim().startsWith('//'));
          if (allCommented) {
            toggled = lines.map(l => l.replace(/^(\s*)\/\/\s?/, '$1')).join('\n');
          } else if (/^\/\*[\s\S]*\*\/$/.test(trimmed)) {
            toggled = textToToggle.replace(/^(\s*)\/\*\s?([\s\S]*?)\s?\*\/(\s*)$/, '$1$2$3');
          } else {
            toggled = lines.map(l => l.trim() ? l.replace(/^(\s*)(.*)$/, '$1// $2') : l).join('\n');
          }
        } else {
          if (trimmed.startsWith('//')) {
            toggled = textToToggle.replace(/^(\s*)\/\/\s?/, '$1');
          } else if (/^\/\*[\s\S]*\*\/$/.test(trimmed)) {
            toggled = textToToggle.replace(/^(\s*)\/\*\s?([\s\S]*?)\s?\*\/(\s*)$/, '$1$2$3');
          } else {
            toggled = textToToggle.replace(/^(\s*)(.*)$/, '$1// $2');
          }
        }
      } else {
        // HTML Comment Toggle (<!-- ... -->)
        if (textToToggle.includes('\n')) {
          const lines = textToToggle.split('\n');
          const allCommented = lines.every(l => !l.trim() || (/^<!--[\s\S]*-->$/.test(l.trim())));
          if (allCommented) {
            toggled = lines.map(l => l.replace(/^(\s*)<!--\s?([\s\S]*?)\s?-->(\s*)$/, '$1$2$3')).join('\n');
          } else {
            toggled = lines.map(l => {
              if (!l.trim()) return l;
              return l.replace(/^(\s*)([\s\S]*?)(\s*)$/, '$1<!-- $2 -->$3');
            }).join('\n');
          }
        } else {
          if (/^<!--[\s\S]*-->$/.test(trimmed)) {
            toggled = textToToggle.replace(/^(\s*)<!--\s?([\s\S]*?)\s?-->(\s*)$/, '$1$2$3');
          } else {
            if (!trimmed) {
              toggled = '<!--  -->';
            } else {
              toggled = textToToggle.replace(/^(\s*)([\s\S]*?)(\s*)$/, '$1<!-- $2 -->$3');
            }
          }
        }
      }

      // Apply replacement
      target.textContent = fullText.substring(0, replaceStart) + toggled + fullText.substring(replaceEnd);
      window.DocFlow.Editor?.notifyChange?.();
      window.DocFlow.Editor?.saveSnapshot?.();

      // Restore caret inside target
      try {
        const newCaretPos = replaceStart + toggled.length;
        const treeWalker = document.createTreeWalker(target, NodeFilter.SHOW_TEXT);
        let charCount = 0;
        let targetNode = target;
        let targetOffset = 0;
        while (treeWalker.nextNode()) {
          const curr = treeWalker.currentNode;
          if (charCount + curr.nodeValue.length >= newCaretPos) {
            targetNode = curr;
            targetOffset = newCaretPos - charCount;
            break;
          }
          charCount += curr.nodeValue.length;
        }
        const newRange = document.createRange();
        newRange.setStart(targetNode, Math.min(targetOffset, targetNode.nodeValue ? targetNode.nodeValue.length : 0));
        newRange.collapse(true);
        sel.removeAllRanges();
        sel.addRange(newRange);
      } catch (e) { }

      const langLabel = isCss ? 'CSS' : isJs ? 'JavaScript' : 'HTML tag';
      showToast(`Comment toggled for ${langLabel}`, 'success');
    });

    // Helper: Convert any CSS color (hex, rgb, rgba, hsl, name) to #rrggbb hex string
    function cssColorToHex(colorStr) {
      if (!colorStr) return '#000000';
      const clean = colorStr.trim();
      if (/^#[0-9a-fA-F]{6}$/i.test(clean)) return clean.toLowerCase();
      if (/^#[0-9a-fA-F]{3}$/i.test(clean)) {
        return `#${clean[1]}${clean[1]}${clean[2]}${clean[2]}${clean[3]}${clean[3]}`.toLowerCase();
      }
      try {
        const dummy = document.createElement('div');
        dummy.style.color = clean;
        document.body.appendChild(dummy);
        const comp = window.getComputedStyle(dummy).color;
        document.body.removeChild(dummy);
        const m = comp.match(/^rgba?\((\d+),\s*(\d+),\s*(\d+)/);
        if (m) {
          const r = parseInt(m[1], 10).toString(16).padStart(2, '0');
          const g = parseInt(m[2], 10).toString(16).padStart(2, '0');
          const b = parseInt(m[3], 10).toString(16).padStart(2, '0');
          return `#${r}${g}${b}`.toLowerCase();
        }
      } catch (e) { }
      return '#3b82f6';
    }

    // Unique HTML Tool: Extract Colors into visual palette modal with changable color picker for every color occurrence (Bug 4)
    $('#htmlExtractColorsBtn')?.addEventListener('click', () => {
      const content = getCodeEditorContent('html');
      if (!content.trim()) {
        showToast('No HTML content to extract colors from', 'info');
        return;
      }
      const hexMatches = content.match(/#(?:[0-9a-fA-F]{3,4}){1,2}\b/g) || [];
      const rgbMatches = content.match(/rgba?\([^)]+\)/g) || [];
      const hslMatches = content.match(/hsla?\([^)]+\)/g) || [];

      const colorMap = new Map();
      [...hexMatches, ...rgbMatches, ...hslMatches].forEach(c => {
        const norm = c.trim();
        colorMap.set(norm, (colorMap.get(norm) || 0) + 1);
      });

      const container = $('#htmlColorsGridContainer');
      const badge = $('#htmlColorsCountBadge');
      if (colorMap.size === 0) {
        if (container) container.innerHTML = '<div style="grid-column:1/-1;padding:24px;text-align:center;color:var(--text-muted);font-size:12.5px;">No color codes (#hex, rgb, hsl) found in HTML document.</div>';
        if (badge) badge.textContent = '0 colors found';
      } else {
        if (badge) badge.textContent = `${colorMap.size} unique color(s) found`;
        if (container) {
          container.innerHTML = Array.from(colorMap.entries()).map(([color, count]) => {
            const hexVal = cssColorToHex(color);
            return `
            <div class="html-color-card" data-orig-color="${escHtml(color)}">
              <div class="html-color-left" onclick="navigator.clipboard.writeText('${escHtml(color)}'); window.DocFlow?.UI?.showToast?.('Copied ${escHtml(color)} to clipboard', 'success');" title="Click to copy ${escHtml(color)}">
                <div class="html-color-chip" style="background:${color};"></div>
                <div class="html-color-info">
                  <span class="html-color-hex">${escHtml(color)}</span>
                  <span class="html-color-count">${count} occurrence(s)</span>
                </div>
              </div>
              <div class="html-color-actions">
                <label class="html-color-picker-wrap" title="Pick new color to replace all occurrences in document">
                  <i class="fas fa-eye-dropper" style="font-size:10px;color:var(--text-muted);pointer-events:none;"></i>
                  <input type="color" class="html-color-item-picker" value="${hexVal}" data-old-color="${escHtml(color)}">
                </label>
              </div>
            </div>
          `;
          }).join('');

          // Bind color picker change events to replace occurrences in the document
          container.querySelectorAll('.html-color-item-picker').forEach(picker => {
            picker.addEventListener('change', (e) => {
              const oldColor = e.target.getAttribute('data-old-color');
              const newColor = e.target.value;
              if (!oldColor || !newColor || oldColor.toLowerCase() === newColor.toLowerCase()) return;

              const ed = $('#editor');
              if (!ed) return;
              window.DocFlow.Editor?.saveSnapshot?.();
              const pre = ed.querySelector('pre.html-code-view');
              let currentCode = pre ? pre.textContent : (ed.innerText || ed.textContent || '');

              const escapedOld = oldColor.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
              const regex = new RegExp(escapedOld, 'gi');
              const occurrences = (currentCode.match(regex) || []).length;

              if (occurrences > 0) {
                currentCode = currentCode.replace(regex, newColor);
                if (pre) pre.textContent = currentCode;
                else ed.textContent = currentCode;
                window.DocFlow.Editor?.notifyChange?.();
                window.DocFlow.Editor?.saveSnapshot?.();

                // Update card visual elements
                const card = e.target.closest('.html-color-card');
                if (card) {
                  const chip = card.querySelector('.html-color-chip');
                  if (chip) chip.style.background = newColor;
                  const hexSpan = card.querySelector('.html-color-hex');
                  if (hexSpan) hexSpan.textContent = newColor;
                  card.setAttribute('data-orig-color', newColor);
                  e.target.setAttribute('data-old-color', newColor);
                }
                showToast(`Replaced ${occurrences} occurrence(s) of ${oldColor} with ${newColor}`, 'success');
              } else {
                showToast(`No remaining occurrences of ${oldColor} found`, 'info');
              }
            });
          });
        }
      }
      window.DocFlow.UI?.openModal?.('#htmlColorsModal');
    });

    $('#htmlColorsCloseBtn')?.addEventListener('click', () => window.DocFlow.UI?.closeModal?.('#htmlColorsModal'));
    $('#htmlColorsDoneBtn')?.addEventListener('click', () => window.DocFlow.UI?.closeModal?.('#htmlColorsModal'));

    $('#htmlExtractAssetsBtn')?.addEventListener('click', async () => {
      const content = getCodeEditorContent('html');
      if (!content.trim()) {
        showToast('No HTML code to extract assets from', 'warning');
        return;
      }
      const styles = Array.from(content.matchAll(/<style\b[^>]*>([\s\S]*?)<\/style>/gi)).map(m => m[1].trim()).filter(Boolean);
      const scripts = Array.from(content.matchAll(/<script\b[^>]*>([\s\S]*?)<\/script>/gi)).map(m => m[1].trim()).filter(Boolean);

      const totalCss = styles.join('\n\n/* --- Next Style Block --- */\n\n');
      const totalJs = scripts.join('\n\n// --- Next Script Block ---\n\n');

      if (!totalCss && !totalJs) {
        showToast('No embedded <style> or <script> blocks found in document', 'info');
        return;
      }

      const combined = `/* =================== EXTRACTED CSS (${styles.length} blocks) =================== */\n${totalCss || '/* No embedded styles */'}\n\n// =================== EXTRACTED JS (${scripts.length} blocks) ===================\n${totalJs || '// No embedded scripts'}`;
      try {
        await navigator.clipboard.writeText(combined);
        showToast(`Extracted ${styles.length} CSS and ${scripts.length} JS block(s) to clipboard!`, 'success');
      } catch (_) {
        showToast(`Found ${styles.length} CSS and ${scripts.length} JS block(s) in HTML`, 'info');
      }
    });

    $('#htmlPreviewBtn')?.addEventListener('click', () => openCodePreviewModal('html'));

    // Helper: Basic Markdown Parser fallback if marked is offline
    function renderBasicMarkdown(md) {
      if (!md) return '';
      let html = escHtml(md);
      html = html.replace(/```([a-zA-Z0-9]*)\n([\s\S]*?)```/g, '<pre><code class="lang-$1">$2</code></pre>');
      html = html.replace(/`([^`]+)`/g, '<code>$1</code>');
      html = html.replace(/^######\s+(.+)$/gm, '<h6>$1</h6>');
      html = html.replace(/^#####\s+(.+)$/gm, '<h5>$1</h5>');
      html = html.replace(/^####\s+(.+)$/gm, '<h4>$1</h4>');
      html = html.replace(/^###\s+(.+)$/gm, '<h3>$1</h3>');
      html = html.replace(/^##\s+(.+)$/gm, '<h2>$1</h2>');
      html = html.replace(/^#\s+(.+)$/gm, '<h1>$1</h1>');
      html = html.replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>');
      html = html.replace(/\*([^*]+)\*/g, '<em>$1</em>');
      html = html.replace(/~~([^~]+)~~/g, '<del>$1</del>');
      html = html.replace(/^>\s+(.+)$/gm, '<blockquote>$1</blockquote>');
      html = html.replace(/^[*-]\s+(.+)$/gm, '<li>$1</li>');
      html = html.replace(/^\d+\.\s+(.+)$/gm, '<li>$1</li>');
      html = html.replace(/!\[([^\]]*)\]\(([^)]+)\)/g, '<img src="$2" alt="$1" style="max-width:100%;">');
      html = html.replace(/\[([^\]]+)\]\(([^)]+)\)/g, '<a href="$2" target="_blank">$1</a>');
      html = html.replace(/\n\n/g, '<br><br>');
      return html;
    }

    // Helper: Get raw source for HTML & MD editors
    function getCodeEditorContent(mode) {
      const ed = $('#editor');
      if (!ed) return '';
      const pre = ed.querySelector(`pre.${mode}-code-view`);
      if (pre) return (pre.innerText || pre.textContent || '').trim();
      const activeTab = window.DocFlow?.UI?.Tabs?.get?.(window.DocFlow?.UI?.Tabs?.activeId);
      if (mode === 'html') {
        if (activeTab && !activeTab.modified && activeTab.rawHtmlSource) {
          return activeTab.rawHtmlSource;
        }
        const text = (ed.innerText || ed.textContent || '').trim();
        if (text.startsWith('<') || text.includes('<!DOCTYPE') || text.includes('<html') || text.includes('</div>') || text.includes('</body>')) {
          return text;
        }
        return `<!DOCTYPE html>\n<html lang="en">\n<head>\n  <meta charset="UTF-8">\n  <title>Preview</title>\n  <style>\n    body { font-family: system-ui, sans-serif; padding: 24px; line-height: 1.6; color: #1e293b; background: #ffffff; }\n  </style>\n</head>\n<body>\n${ed.innerHTML}\n</body>\n</html>`;
      } else if (mode === 'md') {
        if (activeTab && !activeTab.modified && activeTab.rawMdSource) {
          return activeTab.rawMdSource;
        }
        if (window.DocFlow?.FileIO?.domToRichMarkdown) {
          const mdConverted = window.DocFlow.FileIO.domToRichMarkdown(ed);
          if (mdConverted && mdConverted.trim()) return mdConverted;
        }
        const text = (ed.innerText || ed.textContent || '').trim();
        if (text) return text;
        const clone = ed.cloneNode(true);
        clone.querySelectorAll('br').forEach(b => b.replaceWith('\n'));
        clone.querySelectorAll('p, div, h1, h2, h3, h4, h5, h6, li, tr').forEach(el => {
          el.prepend(document.createTextNode('\n'));
          el.append(document.createTextNode('\n'));
        });
        return (clone.textContent || '').replace(/\r\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
      }
      return (ed.innerText || ed.textContent || '').trim();
    }

    // ==========================================================================
    // Mermaid & Flowchart Diagram Renderer (Bug 1: Mermaid live preview)
    // ==========================================================================

    function buildFallbackFlowchartSvg(text) {
      if (!text) return '';
      const lines = text.split('\n').map(l => l.trim()).filter(Boolean);

      const nodes = new Map();
      const edges = [];

      function getOrCreateNode(id, rawDef = '') {
        const cleanId = id.trim();
        if (!nodes.has(cleanId)) {
          let label = cleanId;
          let shape = 'rect';

          if (rawDef) {
            if (rawDef.includes('{') && rawDef.includes('}')) {
              shape = 'diamond';
              label = rawDef.substring(rawDef.indexOf('{') + 1, rawDef.lastIndexOf('}'));
            } else if (rawDef.includes('([') && rawDef.includes('])')) {
              shape = 'stadium';
              label = rawDef.substring(rawDef.indexOf('([') + 2, rawDef.lastIndexOf('])'));
            } else if (rawDef.includes('((') && rawDef.includes('))')) {
              shape = 'circle';
              label = rawDef.substring(rawDef.indexOf('((') + 2, rawDef.lastIndexOf('))'));
            } else if (rawDef.includes('[') && rawDef.includes(']')) {
              shape = 'rect';
              label = rawDef.substring(rawDef.indexOf('[') + 1, rawDef.lastIndexOf(']'));
            }
          }
          nodes.set(cleanId, { id: cleanId, label: label.trim(), shape });
        } else if (rawDef) {
          const existing = nodes.get(cleanId);
          if (rawDef.includes('{') && rawDef.includes('}')) {
            existing.shape = 'diamond';
            existing.label = rawDef.substring(rawDef.indexOf('{') + 1, rawDef.lastIndexOf('}')).trim();
          } else if (rawDef.includes('[') && rawDef.includes(']')) {
            existing.label = rawDef.substring(rawDef.indexOf('[') + 1, rawDef.lastIndexOf(']')).trim();
          }
        }
        return nodes.get(cleanId);
      }

      for (const line of lines) {
        if (/^(graph|flowchart)\s+/i.test(line) || line.startsWith('%%')) continue;

        const edgeMatch = line.match(/^([A-Za-z0-9_-]+(?:\[[^\]]+\]|\{[^}]+\}|\([^)]+\))?)\s*(-->|---|==>|-\.->)\s*(?:\|([^|]+)\|\s*)?([A-Za-z0-9_-]+(?:\[[^\]]+\]|\{[^}]+\}|\([^)]+\))?)$/);

        if (edgeMatch) {
          const rawA = edgeMatch[1];
          const arrow = edgeMatch[2];
          const edgeLabel = edgeMatch[3] ? edgeMatch[3].trim() : '';
          const rawB = edgeMatch[4];

          const idA = rawA.match(/^([A-Za-z0-9_-]+)/)[1];
          const idB = rawB.match(/^([A-Za-z0-9_-]+)/)[1];

          getOrCreateNode(idA, rawA);
          getOrCreateNode(idB, rawB);

          edges.push({ from: idA, to: idB, label: edgeLabel, arrow });
        } else {
          const singleMatch = line.match(/^([A-Za-z0-9_-]+)(\[[^\]]+\]|\{[^}]+\}|\([^)]+\))$/);
          if (singleMatch) {
            getOrCreateNode(singleMatch[1], singleMatch[0]);
          }
        }
      }

      if (nodes.size === 0) return '';

      const inDegree = new Map();
      nodes.forEach((_, id) => inDegree.set(id, 0));
      edges.forEach(e => {
        if (inDegree.has(e.to)) inDegree.set(e.to, inDegree.get(e.to) + 1);
      });

      const levels = new Map();
      const queue = [];
      nodes.forEach((_, id) => {
        if (inDegree.get(id) === 0) {
          levels.set(id, 0);
          queue.push(id);
        }
      });

      if (queue.length === 0) {
        const firstId = nodes.keys().next().value;
        levels.set(firstId, 0);
        queue.push(firstId);
      }

      while (queue.length > 0) {
        const curr = queue.shift();
        const currLvl = levels.get(curr) || 0;
        const outEdges = edges.filter(e => e.from === curr);
        for (const e of outEdges) {
          if (!levels.has(e.to) || levels.get(e.to) < currLvl + 1) {
            levels.set(e.to, currLvl + 1);
            queue.push(e.to);
          }
        }
      }

      nodes.forEach((_, id) => {
        if (!levels.has(id)) levels.set(id, 0);
      });

      const levelGroups = [];
      levels.forEach((lvl, id) => {
        while (levelGroups.length <= lvl) levelGroups.push([]);
        levelGroups[lvl].push(id);
      });

      const svgWidth = 480;
      const levelHeight = 85;
      const marginTop = 35;
      const svgHeight = Math.max(200, levelGroups.length * levelHeight + marginTop + 25);

      const nodeCoords = new Map();

      levelGroups.forEach((grp, lvlIdx) => {
        const y = marginTop + lvlIdx * levelHeight;
        const count = grp.length;
        const step = svgWidth / (count + 1);

        grp.forEach((nodeId, idx) => {
          const node = nodes.get(nodeId);
          const x = step * (idx + 1);
          const isDiamond = node.shape === 'diamond';
          const w = isDiamond ? 105 : 95;
          const h = isDiamond ? 48 : 36;
          nodeCoords.set(nodeId, { x, y, w, h, node });
        });
      });

      let svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${svgWidth} ${svgHeight}" width="100%" style="max-width:440px;height:auto;display:block;margin:0 auto;font-family:system-ui,-apple-system,sans-serif;">\n`;
      svg += `  <defs>\n`;
      svg += `    <marker id="arrowhead" markerWidth="8" markerHeight="6" refX="7" refY="3" orient="auto">\n`;
      svg += `      <polygon points="0 0, 8 3, 0 6" fill="#64748b" />\n`;
      svg += `    </marker>\n`;
      svg += `    <linearGradient id="blueGrad" x1="0%" y1="0%" x2="100%" y2="100%">\n`;
      svg += `      <stop offset="0%" stop-color="#38bdf8"/>\n`;
      svg += `      <stop offset="100%" stop-color="#0284c7"/>\n`;
      svg += `    </linearGradient>\n`;
      svg += `    <linearGradient id="amberGrad" x1="0%" y1="0%" x2="100%" y2="100%">\n`;
      svg += `      <stop offset="0%" stop-color="#fbbf24"/>\n`;
      svg += `      <stop offset="100%" stop-color="#d97706"/>\n`;
      svg += `    </linearGradient>\n`;
      svg += `    <linearGradient id="greenGrad" x1="0%" y1="0%" x2="100%" y2="100%">\n`;
      svg += `      <stop offset="0%" stop-color="#34d399"/>\n`;
      svg += `      <stop offset="100%" stop-color="#059669"/>\n`;
      svg += `    </linearGradient>\n`;
      svg += `    <linearGradient id="purpleGrad" x1="0%" y1="0%" x2="100%" y2="100%">\n`;
      svg += `      <stop offset="0%" stop-color="#a855f7"/>\n`;
      svg += `      <stop offset="100%" stop-color="#7e22ce"/>\n`;
      svg += `    </linearGradient>\n`;
      svg += `    <filter id="diagShadow" x="-10%" y="-10%" width="120%" height="120%">\n`;
      svg += `      <feDropShadow dx="0" dy="2" stdDeviation="3" flood-opacity="0.12"/>\n`;
      svg += `    </filter>\n`;
      svg += `  </defs>\n`;

      edges.forEach(e => {
        const src = nodeCoords.get(e.from);
        const dst = nodeCoords.get(e.to);
        if (!src || !dst) return;

        const startX = src.x;
        const startY = src.y + (src.h / 2);
        const endX = dst.x;
        const endY = dst.y - (dst.h / 2);

        let pathD = '';
        if (Math.abs(startX - endX) < 5) {
          pathD = `M ${startX} ${startY} L ${endX} ${endY}`;
        } else {
          const midY = (startY + endY) / 2;
          pathD = `M ${startX} ${startY} C ${startX} ${midY}, ${endX} ${midY}, ${endX} ${endY}`;
        }

        svg += `  <path d="${pathD}" fill="none" stroke="#64748b" stroke-width="2" marker-end="url(#arrowhead)"/>\n`;

        if (e.label) {
          const labelX = (startX + endX) / 2 + (startX < endX ? 14 : -14);
          const labelY = (startY + endY) / 2;
          const pillWidth = Math.max(34, e.label.length * 8 + 12);
          svg += `  <g transform="translate(${labelX}, ${labelY})">\n`;
          svg += `    <rect x="${-pillWidth / 2}" y="-10" width="${pillWidth}" height="20" rx="10" fill="#f8fafc" stroke="#cbd5e1" stroke-width="1.2"/>\n`;
          svg += `    <text x="0" y="0" text-anchor="middle" dominant-baseline="central" font-size="11" font-weight="700" fill="#334155">${escHtml(e.label)}</text>\n`;
          svg += `  </g>\n`;
        }
      });

      nodeCoords.forEach((item, id) => {
        const { x, y, w, h, node } = item;
        const label = node.label || id;
        const lowerLabel = label.toLowerCase();

        let fillGrad = 'url(#blueGrad)';
        let strokeCol = '#0284c7';
        let textColor = '#ffffff';

        if (node.shape === 'diamond') {
          fillGrad = 'url(#amberGrad)';
          strokeCol = '#b45309';
          textColor = '#ffffff';
        } else if (lowerLabel.includes('finish') || lowerLabel.includes('end') || lowerLabel.includes('success')) {
          fillGrad = 'url(#greenGrad)';
          strokeCol = '#047857';
          textColor = '#ffffff';
        } else if (lowerLabel.includes('alternate') || lowerLabel.includes('error') || lowerLabel.includes('retry')) {
          fillGrad = 'url(#purpleGrad)';
          strokeCol = '#6b21a8';
          textColor = '#ffffff';
        }

        svg += `  <g transform="translate(${x}, ${y})" filter="url(#diagShadow)">\n`;

        if (node.shape === 'diamond') {
          const hw = w / 2;
          const hh = h / 2;
          svg += `    <polygon points="0,${-hh} ${hw},0 0,${hh} ${-hw},0" fill="${fillGrad}" stroke="${strokeCol}" stroke-width="2"/>\n`;
          svg += `    <text x="0" y="0" text-anchor="middle" dominant-baseline="central" font-size="12" font-weight="700" fill="${textColor}">${escHtml(label)}</text>\n`;
        } else if (node.shape === 'stadium' || lowerLabel.includes('start')) {
          svg += `    <rect x="${-w / 2}" y="${-h / 2}" width="${w}" height="${h}" rx="22" fill="${fillGrad}" stroke="${strokeCol}" stroke-width="2"/>\n`;
          svg += `    <text x="0" y="0" text-anchor="middle" dominant-baseline="central" font-size="12" font-weight="700" fill="${textColor}">${escHtml(label)}</text>\n`;
        } else {
          svg += `    <rect x="${-w / 2}" y="${-h / 2}" width="${w}" height="${h}" rx="8" fill="${fillGrad}" stroke="${strokeCol}" stroke-width="2"/>\n`;
          svg += `    <text x="0" y="0" text-anchor="middle" dominant-baseline="central" font-size="12" font-weight="700" fill="${textColor}">${escHtml(label)}</text>\n`;
        }

        svg += `  </g>\n`;
      });

      svg += `</svg>`;
      return svg;
    }

    async function renderMermaidDiagramsInArea(container) {
      if (!container) return;

      if (window.mermaid) {
        try {
          window.mermaid.initialize({
            startOnLoad: false,
            theme: 'default',
            securityLevel: 'loose',
            flowchart: { useMaxWidth: true, htmlLabels: true, curve: 'basis' }
          });
        } catch (e) {
          console.warn('Mermaid init warning', e);
        }
      }

      const preElements = Array.from(container.querySelectorAll('pre'));
      let diagramCount = 0;

      for (const pre of preElements) {
        const codeEl = pre.querySelector('code');
        const className = ((codeEl ? codeEl.className : '') + ' ' + (pre.className || '')).toLowerCase();
        const rawCode = (codeEl ? codeEl.textContent : pre.textContent) || '';
        const trimmed = rawCode.trim();

        const isMermaidClass = /language-mermaid|lang-mermaid|\bmermaid\b/.test(className);
        const isDiagramText = /^(graph\s+(td|tb|bt|rl|lr)|flowchart\s+(td|tb|bt|rl|lr)|sequencediagram|classdiagram|statediagram|erdiagram|journey|gantt|pie|gitgraph)/i.test(trimmed);

        if (isMermaidClass || isDiagramText) {
          diagramCount++;
          const diagId = 'mermaid_diag_' + Date.now() + '_' + diagramCount;

          const wrap = document.createElement('div');
          wrap.className = 'mermaid-diagram-wrap';
          wrap.innerHTML = `
            <div class="mermaid-diagram-title">
              <i class="fas fa-diagram-project" style="color:var(--accent,#0284c7);"></i> Mermaid Diagram
            </div>
            <div class="mermaid-diagram-target" id="${diagId}" style="width:100%;display:flex;justify-content:center;">
              <div style="padding:14px;color:var(--text-muted);font-size:12px;">
                <i class="fas fa-spinner fa-spin"></i> Rendering diagram...
              </div>
            </div>
          `;

          pre.parentNode.replaceChild(wrap, pre);
          const target = wrap.querySelector('.mermaid-diagram-target');

          let renderedSuccess = false;
          if (window.mermaid && typeof window.mermaid.render === 'function') {
            try {
              const result = window.mermaid.render(diagId + '_svg', trimmed);
              if (result && typeof result.then === 'function') {
                const res = await result;
                if (res && res.svg) {
                  target.innerHTML = res.svg;
                  if (res.bindFunctions) {
                    try { res.bindFunctions(target); } catch (_) { }
                  }
                  renderedSuccess = true;
                }
              } else if (typeof result === 'string') {
                target.innerHTML = result;
                renderedSuccess = true;
              }
            } catch (mErr) {
              console.warn('Native Mermaid render error, applying fallback builder:', mErr);
            }
          }

          if (!renderedSuccess) {
            try {
              const fallbackSvg = buildFallbackFlowchartSvg(trimmed);
              if (fallbackSvg) {
                target.innerHTML = fallbackSvg;
                renderedSuccess = true;
              }
            } catch (fErr) {
              console.warn('Fallback flowchart generator error:', fErr);
            }
          }

          if (!renderedSuccess) {
            target.innerHTML = `<pre style="margin:0;padding:12px;background:var(--bg-primary);border:1px solid var(--border);border-radius:6px;font-size:12px;overflow-x:auto;">${escHtml(trimmed)}</pre>`;
          }
        }
      }
    }
    window.DocFlow = window.DocFlow || {};
    window.DocFlow.renderMermaidDiagrams = renderMermaidDiagramsInArea;

    // 14. Code Preview Modal (Markdown & HTML Live Previews - Issues 3 & 4)
    function openCodePreviewModal(mode) {
      const activeTab = window.DocFlow?.UI?.Tabs?.get(window.DocFlow?.UI?.Tabs?.activeId);
      const tabName = (activeTab?.name || '').toLowerCase();
      const fileType = (activeTab?.fileType || activeTab?.type || '').toLowerCase();

      if (mode === 'md') {
        const isMd = tabName.endsWith('.md') || tabName.endsWith('.markdown') || fileType === 'md' || fileType === 'markdown';
        if (!isMd) {
          showToast('Markdown Preview is only available for Markdown (.md) files', 'warning');
          return;
        }
      } else if (mode === 'html') {
        const isHtml = tabName.endsWith('.html') || tabName.endsWith('.htm') || fileType === 'html';
        if (!isHtml) {
          showToast('HTML Preview is only available for HTML (.html) files', 'warning');
          return;
        }
      }

      const modal = $('#codePreviewModal');
      if (!modal) return;
      const title = $('#previewModalTitle');
      const icon = $('#previewModalIcon');
      const banner = $('#htmlPreviewNoticeBanner');
      const iframe = $('#codePreviewIframe');
      const mdArea = $('#mdPreviewRenderedArea');

      const content = getCodeEditorContent(mode);

      if (mode === 'html') {
        if (title) title.textContent = 'HTML Live Web Preview';
        if (icon) {
          icon.className = 'fas fa-play';
          icon.style.color = '#16a34a';
        }
        if (banner) banner.style.display = 'flex';
        if (mdArea) mdArea.style.display = 'none';
        if (iframe) {
          iframe.style.display = 'block';
          const clean = content.trim();
          const htmlToRender = clean || '<!DOCTYPE html><html><body style="font-family:sans-serif;padding:32px;text-align:center;color:#64748b;"><h3>No HTML code in editor</h3><p>Please insert HTML, CSS, and JS to preview.</p></body></html>';

          iframe.removeAttribute('src');
          iframe.srcdoc = htmlToRender;
        }
        showToast('Previewing single-file HTML, CSS, and JS', 'info');
      } else {
        if (title) title.textContent = 'Markdown Rendered Preview';
        if (icon) {
          icon.className = 'fab fa-markdown';
          icon.style.color = '#0284c7';
        }
        if (banner) banner.style.display = 'none';
        if (iframe) iframe.style.display = 'none';
        if (mdArea) {
          mdArea.style.display = 'block';
          const rawMd = content || '# No Content\nType markdown in editor to preview.';
          if (window.marked && typeof window.marked.parse === 'function') {
            mdArea.innerHTML = window.marked.parse(rawMd, { gfm: true, breaks: true });
          } else if (typeof window.marked === 'function') {
            mdArea.innerHTML = window.marked(rawMd);
          } else {
            mdArea.innerHTML = renderBasicMarkdown(rawMd);
          }

          // Render Mermaid Diagrams in MD Preview (Bug 1)
          renderMermaidDiagramsInArea(mdArea);
        }
        showToast('Rendered Markdown preview loaded', 'info');
      }

      openModal('#codePreviewModal');
    }

    const previewContainer = $('#previewFrameContainer');
    const updatePreviewDevice = (btn, width) => {
      $$('.preview-device-pills .fmt-btn').forEach(b => b.classList.remove('active'));
      btn?.classList.add('active');
      if (previewContainer) previewContainer.style.maxWidth = width;
    };

    $('#previewDesktopBtn')?.addEventListener('click', () => updatePreviewDevice($('#previewDesktopBtn'), '100%'));
    $('#previewTabletBtn')?.addEventListener('click', () => updatePreviewDevice($('#previewTabletBtn'), '768px'));
    $('#previewMobileBtn')?.addEventListener('click', () => updatePreviewDevice($('#previewMobileBtn'), '375px'));

    $('#codePreviewCloseBtn')?.addEventListener('click', () => {
      closeModal('#codePreviewModal');
    });

    $('#previewOpenNewTabBtn')?.addEventListener('click', () => {
      const isHtml = $('#previewModalTitle')?.textContent?.includes('HTML');
      const content = getCodeEditorContent(isHtml ? 'html' : 'md');
      const finalHtml = isHtml
        ? content
        : (window.marked?.parse ? window.marked.parse(content) : (typeof window.marked === 'function' ? window.marked(content) : renderBasicMarkdown(content)));
      const w = window.open();
      if (w) {
        w.document.open();
        w.document.write(finalHtml);
        w.document.close();
      }
    });
  }

  // ==========================================================================
  // Master Initialization
  // ==========================================================================

  function initApp() {
    // 1. Initialize UI foundation
    window.DocFlow.UI.initTheme();
    window.DocFlow.UI.initModals();
    window.DocFlow.UI.initFullscreen();

    // 2. Initialize New Document Modal & Formats
    initNewDocModal();

    // 3. Initialize Modules
    window.DocFlow.Editor.initEditor();
    window.DocFlow.ImageManager.initImageManager();
    window.DocFlow.PDF.initPdfViewer();
    window.DocFlow.Find.initFindOutline();
    window.DocFlow.FileIO.initFileIO();

    // 4. Initialize Ribbon, Auto-Save UI & Symbols
    initRibbon();
    initSymbolsModal();
    initCustomBorderModal();
    initPaintModal();
    initGifModal();
    setupSlideInteractions();
    updateAutoSaveUI();

    // 5. Wire Global Action Buttons
    $('#newBtn')?.addEventListener('click', () => openModal('#newDocModal'));
    $('#tabAdd')?.addEventListener('click', () => openModal('#newDocModal'));
    $('#emptyNewBtn')?.addEventListener('click', () => openModal('#newDocModal'));

    // Wire Recent Tabs Button & Sidebar Dropdown (Requirement 2)
    const tabRecentBtn = $('#tabRecentBtn');
    const recentTabsDropdown = $('#recentTabsDropdown');
    const recentTabsCloseBtn = $('#recentTabsCloseBtn');
    const recentTabsSearchInput = $('#recentTabsSearchInput');
    const recentTabsClearBtn = $('#recentTabsClearBtn');

    function toggleRecentDropdown(forceState) {
      if (!recentTabsDropdown) return;
      const isOpen = recentTabsDropdown.style.display !== 'none';
      const shouldOpen = forceState !== undefined ? forceState : !isOpen;

      if (shouldOpen) {
        // Ensure dropdown stays below tabRecentBtn and never extends past status bar (Issue 2)
        const btnRect = tabRecentBtn ? tabRecentBtn.getBoundingClientRect() : null;
        const statusBar = $('.statusbar');
        const statusHeight = statusBar ? statusBar.offsetHeight : 26;
        const spaceBelow = btnRect ? Math.max(120, window.innerHeight - btnRect.bottom - statusHeight - 12) : 360;
        const safeMaxHeight = Math.min(spaceBelow, 400);
        recentTabsDropdown.style.maxHeight = `${safeMaxHeight}px`;

        recentTabsDropdown.style.display = 'flex';
        tabRecentBtn?.classList.add('active');
        Recent.renderDropdown(recentTabsSearchInput?.value || '');
        setTimeout(() => recentTabsSearchInput?.focus(), 50);
      } else {
        recentTabsDropdown.style.display = 'none';
        tabRecentBtn?.classList.remove('active');
      }
    }

    tabRecentBtn?.addEventListener('click', (e) => {
      e.stopPropagation();
      toggleRecentDropdown();
    });

    recentTabsCloseBtn?.addEventListener('click', (e) => {
      e.stopPropagation();
      toggleRecentDropdown(false);
    });

    recentTabsSearchInput?.addEventListener('input', (e) => {
      Recent.renderDropdown(e.target.value);
    });

    recentTabsClearBtn?.addEventListener('click', (e) => {
      e.stopPropagation();
      window.DocFlow?.UI?.Tabs?.closeAll();
      Recent.clear();
      Recent.renderDropdown();
      Recent.render();
      showToast('All open files closed and recent documents cleared', 'info');
    });

    document.addEventListener('click', (e) => {
      if (recentTabsDropdown && recentTabsDropdown.style.display !== 'none') {
        if (!recentTabsDropdown.contains(e.target) && !tabRecentBtn?.contains(e.target)) {
          toggleRecentDropdown(false);
        }
      }
    });

    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && recentTabsDropdown && recentTabsDropdown.style.display !== 'none') {
        toggleRecentDropdown(false);
      }
    });

    // Issue 1: Brand Home anchor link reliably returns to the main home dashboard
    $('#brandHomeLink')?.addEventListener('click', (e) => {
      e.preventDefault();
      if (document.activeElement && (document.activeElement.isContentEditable || document.activeElement.closest?.('#editor, #wordpageApp, [contenteditable="true"]'))) {
        try { document.activeElement.blur(); } catch (_) { }
      }
      $$('.modal-overlay.show').forEach(m => closeModal(m));
      if (window.DocFlow?.UI?.Tabs) {
        window.DocFlow.UI.Tabs.saveCurrent();
        window.DocFlow.UI.Tabs.activeId = null;
        window.DocFlow.UI.Tabs.save();
        window.DocFlow.UI.Tabs.render();
      }
      switchMode('empty');
      Recent.render();
      updateTopbar('DocFlow', false);
      switchRibbonTab('home');
      try {
        history.replaceState(null, '', '#home');
      } catch (_) { }
    });

    initKeyboardShortcuts();

    // 6. Initial State & Render Recent Documents on Empty Screen
    switchMode('empty');
    Recent.render();
    updateBtnStates();

    // 7. Restore persisted tabs from localStorage (Issue 1: respect #home link)
    const isHomeHash = window.location.hash === '#home';
    if (window.DocFlow.UI.Tabs.load() && window.DocFlow.UI.Tabs.list.length > 0) {
      if (!isHomeHash && window.DocFlow.UI.Tabs.activeId) {
        const activeTab = window.DocFlow.UI.Tabs.get(window.DocFlow.UI.Tabs.activeId);
        if (activeTab) {
          window.DocFlow.UI.Tabs.activateTab(activeTab);
          applyPersistedLayoutSettings(activeTab);
        }
      } else {
        window.DocFlow.UI.Tabs.activeId = null;
        switchMode('empty');
        Recent.render();
        updateTopbar('DocFlow', false);
      }
      window.DocFlow.UI.Tabs.render();
      setupExcelInteractions();
    } else {
      applyPersistedLayoutSettings(null);
    }

    initMobilePinchZoom();

    // 8. Save before window unloads
    window.addEventListener('beforeunload', () => {
      window.DocFlow.UI.Tabs.saveCurrent();
      window.DocFlow.UI.Tabs.save();
    });
  }

  // Expose methods on DocFlow namespace
  window.DocFlow.PdfStore = PdfStore;
  window.DocFlow.Recent = Recent;
  window.DocFlow.triggerAutoSaveTimer = triggerAutoSaveTimer;
  window.DocFlow.setFileTabDot = setFileTabDot;
  window.DocFlow.updateAutoSaveUI = updateAutoSaveUI;
  window.DocFlow.switchMode = switchMode;
  window.DocFlow.updateTopbar = updateTopbar;
  window.DocFlow.setModified = setModified;
  window.DocFlow.handleTabSave = handleTabSave;
  window.DocFlow.setupExcelInteractions = setupExcelInteractions;
  window.DocFlow.jumpToExcelCoord = jumpToExcelCoord;
  window.DocFlow.startSlideShow = startSlideShow;
  window.DocFlow.insertPptSlide = insertPptSlide;
  window.DocFlow.insertChartIntoDocument = insertChartIntoDocument;
  window.DocFlow.updateExcelChartPositions = updateExcelChartPositions;
  window.DocFlow.togglePageOrientation = togglePageOrientation;
  window.DocFlow.togglePageBorders = togglePageBorders;
  window.DocFlow.setPrintArea = setPrintArea;
  window.DocFlow.isPptxDocument = isPptxDocument;
  window.DocFlow.isExcelExtensionDoc = isExcelExtensionDoc;
  window.DocFlow.isPdfExtensionDoc = isPdfExtensionDoc;
  window.DocFlow.placePptSlideElement = placePptSlideElement;
  window.DocFlow.dragPptSlideElementTo = dragPptSlideElementTo;
  window.DocFlow.getCurrentActiveSlideIndex = () => currentActiveSlideIndex;
  window.DocFlow.updatePptSidebar = updatePptSidebar;
  window.DocFlow.selectPptSlide = selectPptSlide;
  window.DocFlow.deletePptSlide = deletePptSlide;
  window.DocFlow.duplicatePptSlide = duplicatePptSlide;
  window.DocFlow.insertExcelSheetTable = insertExcelSheetTable;
  window.DocFlow.handleExcelTableAction = handleExcelTableAction;
  window.DocFlow.applyExcelFormula = applyExcelFormula;
  window.DocFlow.switchRibbonTab = switchRibbonTab;
  window.DocFlow.triggerPrint = triggerPrint;
  window.DocFlow.invokeSystemPrint = invokeSystemPrint;
  window.DocFlow.cleanupPrintArtifacts = cleanupPrintArtifacts;
  window.DocFlow.syncPrintPageStyle = setupDynamicDocPrintStyle;
  window.DocFlow.initApp = initApp;

  // Run when DOM is ready
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', initApp);
  } else {
    initApp();
  }

})(window);