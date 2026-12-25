<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Neha Digital Print — ID Card Builder v2.1 (Front &amp; Back)</title>
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+Arabic:wght@400;600;700&family=Noto+Sans+Devanagari:wght@400;600;700&family=Noto+Sans+Gujarati:wght@400;600;700&family=Noto+Sans+JP:wght@400;600;700&family=Noto+Sans+KR:wght@400;600;700&family=Noto+Sans:wght@400;600;700&display=swap" rel="stylesheet" />
  <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js"></script>
  <style>
    :root {
      --bg: #0f172a; --panel: #111827; --card: #1f2937; --text: #f8fafc;
      --muted: #94a3b8; --accent: #2563eb; --border: #334155;
      --ok: #16a34a; --bad: #dc2626;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: 'Noto Sans', 'Noto Sans Devanagari', 'Noto Sans Gujarati', 'Noto Sans Arabic', 'Noto Sans JP', 'Noto Sans KR', sans-serif;
      background: var(--bg); color: var(--text);
    }
    header {
      display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 12px;
      padding: 14px 20px; background: var(--panel); border-bottom: 1px solid var(--border);
    }
    header h1 { margin: 0; font-size: 18px; }
    header p { margin: 2px 0 0; font-size: 12px; color: var(--muted); }
    .actions { display: flex; flex-wrap: wrap; gap: 8px; }
    button, select, input[type="text"], input[type="number"] {
      font-family: inherit; font-size: 13px; border-radius: 6px;
      border: 1px solid var(--border); background: var(--card); color: var(--text); padding: 7px 10px;
    }
    button { cursor: pointer; font-weight: 600; }
    button.primary { background: var(--accent); border-color: var(--accent); }
    button.active-side { background: var(--accent); border-color: var(--accent); }
    .layout { display: grid; grid-template-columns: 350px 1fr; min-height: calc(100vh - 68px); }
    aside { background: var(--panel); border-right: 1px solid var(--border); padding: 14px; overflow-y: auto; max-height: calc(100vh - 68px); }
    section.panel-box { border: 1px solid var(--border); border-radius: 8px; padding: 10px; margin-bottom: 12px; background: rgba(15, 23, 42, 0.55); }
    section.panel-box h3 { margin: 0 0 8px; font-size: 13px; color: #e2e8f0; }
    .row { display: flex; gap: 8px; margin-bottom: 8px; align-items: center; }
    .row > * { flex: 1; min-width: 0; }
    label.field { display: block; font-size: 11px; color: var(--muted); margin-bottom: 3px; }
    .check { display: flex; align-items: center; gap: 6px; font-size: 12px; margin-bottom: 6px; }
    main { padding: 16px; overflow: auto; }
    .tabs, .side-bar { display: flex; gap: 8px; margin-bottom: 14px; flex-wrap: wrap; align-items: center; }
    .tab-btn.active { background: var(--accent); border-color: var(--accent); }
    .tab-pane { display: none; }
    .tab-pane.active { display: block; }

    .card-pair { display: flex; flex-wrap: wrap; gap: 14px; align-items: flex-start; }
    .id-card {
      position: relative; background: #fff; color: #0f172a; border-radius: 10px; overflow: hidden;
      box-shadow: 0 10px 24px rgba(0,0,0,0.35); display: flex; flex-direction: column; justify-content: space-between;
      border: 1px solid #cbd5e1;
    }
    .id-top { padding: 8px 10px; color: #fff; background: var(--brand, #1d4ed8); font-weight: 700; display: flex; align-items: center; gap: 8px; }
    .id-top img { width: 26px; height: 26px; object-fit: contain; background: #fff; border-radius: 4px; padding: 2px; }
    .id-body { padding: 10px; display: flex; gap: 10px; align-items: flex-start; flex: 1; }
    .id-photo { width: 28%; aspect-ratio: 3 / 4; border: 1px solid #cbd5e1; border-radius: 6px; background: #f1f5f9; overflow: hidden; flex-shrink: 0; display: flex; align-items: center; justify-content: center; font-size: 10px; color: #64748b; }
    .id-photo img { width: 100%; height: 100%; object-fit: cover; }
    .id-meta { flex: 1; min-width: 0; }
    .id-field { overflow: hidden; display: -webkit-box; -webkit-box-orient: vertical; word-break: break-word; transform-origin: left center; }
    .id-name { font-weight: 700; margin-bottom: 2px; }
    .id-role { color: #334155; font-weight: 600; margin-bottom: 2px; }
    .id-extra, .id-contact, .id-address { color: #475569; margin-top: 2px; }
    .id-footer { padding: 5px 10px; font-size: 10px; background: #f8fafc; border-top: 1px solid #e2e8f0; display: flex; justify-content: space-between; }

    .id-back-body { padding: 12px; display: flex; flex-direction: column; justify-content: space-between; flex: 1; gap: 8px; }
    .mag-stripe { height: 22px; background: #0f172a; margin-top: 8px; }
    .back-box { border: 1px dashed #94a3b8; border-radius: 6px; padding: 8px; font-size: 11px; color: #334155; background: #f8fafc; }
    .back-terms { font-size: 10px; color: #475569; white-space: pre-line; }

    .rtl { direction: rtl; unicode-bidi: isolate; transform-origin: right center; }
    .grid-cards { display: grid; grid-template-columns: repeat(auto-fill, minmax(260px, 1fr)); gap: 14px; }
    .stress-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(320px, 1fr)); gap: 14px; }
    .stress-item { border: 1px solid var(--border); border-radius: 8px; padding: 10px; background: var(--panel); }
    .badge { display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 11px; font-weight: 700; }
    .badge.ok { background: rgba(22,163,74,0.2); color: #86efac; }
    .badge.bad { background: rgba(220,38,38,0.2); color: #fca5a5; }
    table { width: 100%; border-collapse: collapse; font-size: 12px; margin-top: 10px; }
    th, td { border: 1px solid var(--border); padding: 6px 8px; text-align: left; }
    th { background: var(--panel); }
    .sheet-page { background: #fff; color: #000; margin: 0 auto 18px; padding: 10mm; display: grid; gap: 4mm; page-break-after: always; }
    .sheet-label { grid-column: 1 / -1; font-size: 10px; color: #475569; font-weight: 700; }
    .sheet-cell { position: relative; border: 1px dashed #cbd5e1; display: flex; align-items: center; justify-content: center; }

    @media print {
      header, aside, .tabs, .side-bar, #singleTab, #bulkTab, #stressTab { display: none !important; }
      body, main, #printTab { background: #fff !important; padding: 0 !important; margin: 0 !important; }
      .sheet-page { margin: 0 !important; box-shadow: none !important; }
    }
  </style>
</head>
<body>
  <header>
    <div>
      <h1>Neha Digital Print — ID Card Builder v2.1</h1>
      <p>Front &amp; Back Sides • 54×86 mm to 4×6 in • Multi-Language • Auto Photo Match • Print Sheets</p>
    </div>
    <div class="actions">
      <button id="sampleXlsxBtn">Download Sample .xlsx</button>
      <button id="stressSampleBtn">Load Extreme Multi-Lang Data</button>
      <button class="primary" onclick="window.print()">Print / Save PDF</button>
    </div>
  </header>

  <div class="layout">
    <aside>
      <section class="panel-box">
        <h3>1. Card Size &amp; Branding</h3>
        <div class="row">
          <div>
            <label class="field">Preset Size</label>
            <select id="sizePreset">
              <option value="54x86mm">54 × 86 mm (CR80)</option>
              <option value="2.5x4in">2.5 × 4 in</option>
              <option value="2.5x5in">2.5 × 5 in</option>
              <option value="3.5x5in">3.5 × 5 in</option>
              <option value="4x6in">4 × 6 in</option>
              <option value="custom">Custom</option>
            </select>
          </div>
          <div>
            <label class="field">Orientation</label>
            <select id="orientation">
              <option value="portrait">Portrait</option>
              <option value="landscape">Landscape</option>
            </select>
          </div>
        </div>
        <div class="row" id="customDims" style="display:none;">
          <input id="customW" type="number" step="0.5" value="3.0" />
          <input id="customH" type="number" step="0.5" value="4.5" />
          <select id="customUnit"><option value="in">in</option><option value="mm">mm</option></select>
        </div>
        <div class="row">
          <div><label class="field">Brand Color</label><input id="brandColor" type="color" value="#1d4ed8" style="width:100%;height:34px;padding:2px;" /></div>
          <div><label class="field">Logo Upload</label><input id="logoInput" type="file" accept="image/*" style="width:100%;font-size:11px;" /></div>
        </div>
      </section>

      <section class="panel-box">
        <h3>2. Back Side Settings</h3>
        <label class="check"><input id="showMagStripe" type="checkbox" checked /> Show magnetic stripe</label>
        <label class="field">Back Heading</label>
        <input id="bHeading" type="text" value="EMERGENCY &amp; RETURN INFO" style="width:100%;margin-bottom:6px;" />
        <label class="field">Terms / Notes (supports multi-line)</label>
        <textarea id="bTerms" rows="3" style="width:100%;font-family:inherit;font-size:12px;border-radius:6px;border:1px solid var(--border);background:var(--card);color:var(--text);padding:7px;">If found, please return to Neha Digital Print, Unit 312, Jogani Industrial Premises, Chunabhatti, Mumbai 400022.</textarea>
      </section>

      <section class="panel-box">
        <h3>3. Single Card Data</h3>
        <div class="row">
          <input id="sId" type="text" value="EMP-101" placeholder="ID" />
          <input id="sCompany" type="text" value="Neha Digital Print" placeholder="Company" />
        </div>
        <div class="row"><input id="sName" type="text" value="Harshvardhan Mehta" placeholder="Name" /></div>
        <div class="row">
          <input id="sRole" type="text" value="Operations Head" placeholder="Designation" />
          <input id="sExtra" type="text" value="B+ • Print" placeholder="Dept / Extra" />
        </div>
        <div class="row"><input id="sContact" type="text" value="+91 70451 12099" placeholder="Contact" /></div>
        <div class="row"><input id="sAddress" type="text" value="Unit 312, Jogani Industrial Premises, Chunabhatti, Mumbai" placeholder="Address" /></div>
        <div class="row"><input id="sPhoto" type="file" accept="image/*" style="font-size:11px;" /></div>
      </section>

      <section class="panel-box">
        <h3>4. Bulk Excel (.xlsx) &amp; Photo Auto-Upload</h3>
        <label class="field">Upload Excel (.xlsx / .csv)</label>
        <input id="excelInput" type="file" accept=".xlsx,.xls,.csv" style="width:100%;margin-bottom:8px;font-size:11px;" />
        <label class="field">Auto-Match Photos With Column</label>
        <select id="matchColumn" style="width:100%;margin-bottom:6px;">
          <option value="id">ID / Code</option>
          <option value="name">Name</option>
          <option value="contact">Contact</option>
        </select>
        <label class="check"><input id="normCase" type="checkbox" checked /> Case-insensitive match</label>
        <label class="check"><input id="normPunct" type="checkbox" checked /> Ignore spaces, `-`, `_`</label>
        <label class="check"><input id="autoMatchOnUpload" type="checkbox" checked /> Auto-match immediately on upload</label>
        <label class="field">Upload ZIP (.zip) or Multiple Photos</label>
        <input id="photoBundleInput" type="file" accept=".zip,image/*" multiple style="width:100%;font-size:11px;" />
        <div id="matchStats" style="font-size:11px;color:var(--muted);margin-top:6px;">No bulk data loaded yet.</div>
      </section>

      <section class="panel-box">
        <h3>5. Font Stretch, Line Wrap &amp; Manual Controls</h3>
        <label class="check"><input id="autoFitEnabled" type="checkbox" checked /> Enable Auto Fit / Wrap Engine</label>
        <div id="fieldControls"></div>
      </section>

      <section class="panel-box">
        <h3>6. Print Sheet &amp; Duplex Mode</h3>
        <select id="sheetPreset" style="width:100%;margin-bottom:6px;">
          <option value="210x297">A4 (210 × 297 mm)</option>
          <option value="305x457">Dragon / SRA3 (305 × 457 mm)</option>
          <option value="330x483">SRA3+ (330 × 483 mm)</option>
        </select>
        <select id="printMode" style="width:100%;">
          <option value="duplex">Duplex (Front Sheet then Back Sheet per Batch)</option>
          <option value="front">Front Sheets Only</option>
          <option value="back">Back Sheets Only</option>
        </select>
      </section>
    </aside>

    <main>
      <div class="tabs">
        <button class="tab-btn active" data-tab="singleTab">Single Preview</button>
        <button class="tab-btn" data-tab="bulkTab">Bulk Grid &amp; Match Audit</button>
        <button class="tab-btn" data-tab="stressTab">Longest Name / Stress Test</button>
        <button class="tab-btn" data-tab="printTab">Print Sheet Imposition</button>
      </div>

      <div class="side-bar">
        <span style="font-size:12px;color:var(--muted);">Preview Side:</span>
        <button class="side-btn active-side" data-side="both">Front + Back</button>
        <button class="side-btn" data-side="front">Front Only</button>
        <button class="side-btn" data-side="back">Back Only</button>
      </div>

      <div id="singleTab" class="tab-pane active"><div id="singleCardWrap"></div></div>
      <div id="bulkTab" class="tab-pane"><div id="bulkGrid" class="grid-cards"></div><div id="auditTableWrap"></div></div>
      <div id="stressTab" class="tab-pane"><div id="stressGrid" class="stress-grid"></div></div>
      <div id="printTab" class="tab-pane"><div id="sheetContainer"></div></div>
    </main>
  </div>

  <input id="manualRowPhotoInput" type="file" accept="image/*" style="display:none;" />

  <script>
    const FIELDS = [
      { key: 'company', label: 'Company', defSize: 12, defLines: 1, defLh: 1.2 },
      { key: 'name', label: 'Name', defSize: 16, defLines: 2, defLh: 1.15 },
      { key: 'role', label: 'Designation', defSize: 12, defLines: 2, defLh: 1.2 },
      { key: 'extra', label: 'Dept / Extra', defSize: 11, defLines: 1, defLh: 1.2 },
      { key: 'contact', label: 'Contact', defSize: 11, defLines: 1, defLh: 1.2 },
      { key: 'address', label: 'Address', defSize: 10, defLines: 2, defLh: 1.25 }
    ];

    const state = {
      logoUrl: '',
      singlePhoto: '',
      previewSide: 'both',
      records: [
        { id: 'EMP-101', company: 'Neha Digital Print', name: 'Harshvardhan Mehta', role: 'Operations Head', extra: 'B+ • Print', contact: '+91 70451 12099', address: 'Unit 312, Jogani Industrial Premises, Chunabhatti, Mumbai', photo: '' }
      ],
      photoMap: new Map(),
      manualRowIndex: null,
      fieldCfg: Object.fromEntries(FIELDS.map(f => [f.key, { mode: 'auto', size: f.defSize, lines: f.defLines, lh: f.defLh, stretchX: 100 }]))
    };

    const isRTL = (txt = '') => /[\u0600-\u06FF\u0750-\u077F\u0590-\u05FF]/.test(txt);
    const normKey = (v = '') => {
      let s = String(v).replace(/\.[^/.]+$/, '').trim();
      if (document.getElementById('normPunct').checked) s = s.replace(/[\s\-_]+/g, '');
      if (document.getElementById('normCase').checked) s = s.toLowerCase();
      return s;
    };

    function getCardDimsMm() {
      const preset = document.getElementById('sizePreset').value;
      let w = 54, h = 86;
      if (preset === '2.5x4in') { w = 63.5; h = 101.6; }
      else if (preset === '2.5x5in') { w = 63.5; h = 127; }
      else if (preset === '3.5x5in') { w = 88.9; h = 127; }
      else if (preset === '4x6in') { w = 101.6; h = 152.4; }
      else if (preset === 'custom') {
        const cw = parseFloat(document.getElementById('customW').value) || 54;
        const ch = parseFloat(document.getElementById('customH').value) || 86;
        const unit = document.getElementById('customUnit').value;
        w = unit === 'in' ? cw * 25.4 : cw;
        h = unit === 'in' ? ch * 25.4 : ch;
      }
      const orient = document.getElementById('orientation').value;
      if (orient === 'landscape' && h > w) [w, h] = [h, w];
      if (orient === 'portrait' && w > h) [w, h] = [h, w];
      return { w, h };
    }

    function buildFieldControls() {
      const box = document.getElementById('fieldControls');
      box.innerHTML = FIELDS.map(f => {
        const cfg = state.fieldCfg[f.key];
        return `
          <div style="border-top:1px solid var(--border);padding-top:6px;margin-top:6px;">
            <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:4px;">
              <strong style="font-size:12px;">${f.label}</strong>
              <select data-f="${f.key}" data-prop="mode" style="padding:2px 6px;font-size:11px;">
                <option value="auto" ${cfg.mode === 'auto' ? 'selected' : ''}>Auto Wrap+Shrink</option>
                <option value="stretch" ${cfg.mode === 'stretch' ? 'selected' : ''}>Stretch Fit</option>
                <option value="manual" ${cfg.mode === 'manual' ? 'selected' : ''}>Manual</option>
              </select>
            </div>
            <div class="row" style="margin-bottom:4px;">
              <input type="number" min="7" max="36" value="${cfg.size}" data-f="${f.key}" data-prop="size" />
              <select data-f="${f.key}" data-prop="lines">
                <option value="1" ${cfg.lines === 1 ? 'selected' : ''}>1 line</option>
                <option value="2" ${cfg.lines === 2 ? 'selected' : ''}>2 lines</option>
                <option value="3" ${cfg.lines === 3 ? 'selected' : ''}>3 lines</option>
              </select>
              <input type="number" step="0.05" min="0.9" max="2.0" value="${cfg.lh}" data-f="${f.key}" data-prop="lh" />
            </div>
            <div class="row" style="margin-bottom:0;">
              <label class="field" style="margin:0;">Stretch X %: <strong>${cfg.stretchX}%</strong></label>
              <input type="range" min="65" max="135" value="${cfg.stretchX}" data-f="${f.key}" data-prop="stretchX" />
            </div>
          </div>
        `;
      }).join('');

      box.querySelectorAll('[data-f]').forEach(el => {
        el.addEventListener('input', () => {
          const k = el.dataset.f, p = el.dataset.prop;
          state.fieldCfg[k][p] = p === 'mode' ? el.value : (p === 'lh' ? parseFloat(el.value) : parseInt(el.value, 10));
          if (p === 'stretchX') buildFieldControls();
          renderAll();
        });
      });
    }

    function renderFrontHtml(rec, scale = 4.2) {
      const { w, h } = getCardDimsMm();
      const brand = document.getElementById('brandColor').value;
      const col = document.getElementById('matchColumn').value;
      const photoSrc = rec.photo || state.photoMap.get(normKey(rec[col])) || '';
      const styleField = (key, cls) => {
        const cfg = state.fieldCfg[key];
        const dirClass = isRTL(rec[key]) ? 'rtl' : '';
        return `class="id-field ${cls} ${dirClass}" data-field="${key}" style="font-size:${cfg.size}px;line-height:${cfg.lh};-webkit-line-clamp:${cfg.lines};transform:scaleX(${cfg.stretchX / 100});"`;
      };
      return `
        <div class="id-card" style="width:${(w * scale).toFixed(1)}px;height:${(h * scale).toFixed(1)}px;--brand:${brand};">
          <div class="id-top">
            ${state.logoUrl ? `<img src="${state.logoUrl}" alt="logo" />` : ''}
            <div ${styleField('company', 'id-company')}>${rec.company || ''}</div>
          </div>
          <div class="id-body">
            <div class="id-photo">${photoSrc ? `<img src="${photoSrc}" alt="photo" />` : 'PHOTO'}</div>
            <div class="id-meta">
              <div ${styleField('name', 'id-name')}>${rec.name || ''}</div>
              <div ${styleField('role', 'id-role')}>${rec.role || ''}</div>
              <div ${styleField('extra', 'id-extra')}>${rec.extra || ''}</div>
              <div ${styleField('contact', 'id-contact')}>${rec.contact || ''}</div>
              <div ${styleField('address', 'id-address')}>${rec.address || ''}</div>
            </div>
          </div>
          <div class="id-footer"><span>ID: ${rec.id || '-'}</span><span>FRONT</span></div>
        </div>
      `;
    }

    function renderBackHtml(rec, scale = 4.2) {
      const { w, h } = getCardDimsMm();
      const brand = document.getElementById('brandColor').value;
      const showStripe = document.getElementById('showMagStripe').checked;
      const heading = document.getElementById('bHeading').value;
      const terms = document.getElementById('bTerms').value;
      return `
        <div class="id-card" style="width:${(w * scale).toFixed(1)}px;height:${(h * scale).toFixed(1)}px;--brand:${brand};">
          ${showStripe ? '<div class="mag-stripe"></div>' : '<div class="id-top"><div>BACK</div></div>'}
          <div class="id-back-body">
            <div class="back-box">
              <strong style="display:block;margin-bottom:4px;">${heading}</strong>
              <div>ID: ${rec.id || '-'} • ${rec.name || ''}</div>
              <div>Contact: ${rec.contact || '-'}</div>
            </div>
            <div class="back-terms ${isRTL(terms) ? 'rtl' : ''}">${terms}</div>
          </div>
          <div class="id-footer"><span>${rec.company || ''}</span><span>BACK</span></div>
        </div>
      `;
    }

    function renderSidePair(rec, scale) {
      if (state.previewSide === 'front') return renderFrontHtml(rec, scale);
      if (state.previewSide === 'back') return renderBackHtml(rec, scale);
      return `<div class="card-pair">${renderFrontHtml(rec, scale)}${renderBackHtml(rec, scale)}</div>`;
    }

    function applyAutoFit(container) {
      const autoOn = document.getElementById('autoFitEnabled').checked;
      container.querySelectorAll('.id-card').forEach(card => {
        card.querySelectorAll('.id-field').forEach(el => {
          const key = el.dataset.field;
          const cfg = state.fieldCfg[key];
          if (!autoOn || cfg.mode === 'manual') return;
          let size = cfg.size;
          el.style.fontSize = size + 'px';
          let guard = 0;
          while ((el.scrollHeight > el.clientHeight + 1 || el.scrollWidth > el.clientWidth + 1) && size > 7 && guard < 30) {
            size -= 0.5;
            el.style.fontSize = size + 'px';
            guard++;
          }
          if (cfg.mode === 'stretch' && el.scrollWidth > 0 && el.clientWidth > 0) {
            const ratio = Math.max(0.65, Math.min(1.25, el.clientWidth / el.scrollWidth));
            el.style.transform = `scaleX(${ratio.toFixed(2)})`;
          }
        });
      });
    }

    function rematchPhotos() {
      const col = document.getElementById('matchColumn').value;
      let matched = 0;
      state.records.forEach(r => {
        const hit = state.photoMap.get(normKey(r[col] || ''));
        if (hit) { r.photo = hit; matched++; }
      });
      document.getElementById('matchStats').textContent =
        `Records: ${state.records.length} • Photos loaded: ${state.photoMap.size} • Auto-matched: ${matched}`;
    }

    function renderSingle() {
      const rec = {
        id: document.getElementById('sId').value, company: document.getElementById('sCompany').value,
        name: document.getElementById('sName').value, role: document.getElementById('sRole').value,
        extra: document.getElementById('sExtra').value, contact: document.getElementById('sContact').value,
        address: document.getElementById('sAddress').value, photo: state.singlePhoto
      };
      const wrap = document.getElementById('singleCardWrap');
      wrap.innerHTML = renderSidePair(rec, 4.2);
      applyAutoFit(wrap);
    }

    function renderBulk() {
      if (document.getElementById('autoMatchOnUpload').checked) rematchPhotos();
      const grid = document.getElementById('bulkGrid');
      grid.innerHTML = state.records.map((r, idx) => `
        <div>
          ${renderSidePair(r, 2.7)}
          <div style="margin-top:6px;display:flex;gap:6px;align-items:center;">
            <span class="badge ${r.photo ? 'ok' : 'bad'}">${r.photo ? 'Matched' : 'Missing Photo'}</span>
            <button onclick="state.manualRowIndex=${idx};document.getElementById('manualRowPhotoInput').click();" style="padding:3px 8px;font-size:11px;">Assign Photo</button>
          </div>
        </div>
      `).join('');
      applyAutoFit(grid);
      document.getElementById('auditTableWrap').innerHTML = `
        <table><thead><tr><th>#</th><th>ID</th><th>Name</th><th>Contact</th><th>Address</th><th>Photo</th></tr></thead><tbody>
          ${state.records.map((r, i) => `<tr><td>${i+1}</td><td>${r.id||''}</td><td>${r.name||''}</td><td>${r.contact||''}</td><td>${r.address||''}</td><td>${r.photo?'OK':'Missing'}</td></tr>`).join('')}
        </tbody></table>`;
    }

    function renderStressTest() {
      const grid = document.getElementById('stressGrid');
      const keys = ['name', 'role', 'company', 'contact', 'address'];
      grid.innerHTML = keys.map(k => {
        const rec = state.records.reduce((b, r) => String(r[k]||'').length > String(b[k]||'').length ? r : b, state.records[0]);
        return `<div class="stress-item"><div style="margin-bottom:8px;"><strong>Longest ${k.toUpperCase()}</strong> (${String(rec[k]||'').length} chars)</div>${renderSidePair(rec, 2.6)}</div>`;
      }).join('');
      applyAutoFit(grid);
    }

    function buildSheetPages(slice, side, cols, rows, sw, sh, w, h, batchNum) {
      const cells = slice.map(r => `<div class="sheet-cell">${side === 'front' ? renderFrontHtml(r, 3.7795) : renderBackHtml(r, 3.7795)}</div>`).join('');
      return `
        <div class="sheet-page" style="width:${sw}mm;min-height:${sh}mm;grid-template-columns:repeat(${cols}, ${w}mm);grid-auto-rows:${h}mm;">
          <div class="sheet-label">Batch ${batchNum} — ${side.toUpperCase()}</div>
          ${cells}
        </div>
      `;
    }

    function renderPrintSheets() {
      const [sw, sh] = document.getElementById('sheetPreset').value.split('x').map(Number);
      const { w, h } = getCardDimsMm();
      const cols = Math.max(1, Math.floor((sw - 20) / (w + 4)));
      const rows = Math.max(1, Math.floor((sh - 20) / (h + 4)));
      const perPage = cols * rows;
      const mode = document.getElementById('printMode').value;
      const pages = [];
      let batch = 1;
      for (let i = 0; i < state.records.length; i += perPage) {
        const slice = state.records.slice(i, i + perPage);
        if (mode === 'front' || mode === 'duplex') pages.push(buildSheetPages(slice, 'front', cols, rows, sw, sh, w, h, batch));
        if (mode === 'back' || mode === 'duplex') pages.push(buildSheetPages(slice, 'back', cols, rows, sw, sh, w, h, batch));
        batch++;
      }
      const container = document.getElementById('sheetContainer');
      container.innerHTML = pages.join('');
      applyAutoFit(container);
    }

    function renderAll() { renderSingle(); renderBulk(); renderStressTest(); renderPrintSheets(); }

    document.querySelectorAll('.tab-btn').forEach(btn => btn.addEventListener('click', () => {
      document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
      document.querySelectorAll('.tab-pane').forEach(p => p.classList.remove('active'));
      btn.classList.add('active');
      document.getElementById(btn.dataset.tab).classList.add('active');
    }));

    document.querySelectorAll('.side-btn').forEach(btn => btn.addEventListener('click', () => {
      document.querySelectorAll('.side-btn').forEach(b => b.classList.remove('active-side'));
      btn.classList.add('active-side');
      state.previewSide = btn.dataset.side;
      renderAll();
    }));

    document.getElementById('sizePreset').addEventListener('change', e => {
      document.getElementById('customDims').style.display = e.target.value === 'custom' ? 'flex' : 'none';
      renderAll();
    });
    ['orientation','customW','customH','customUnit','brandColor','showMagStripe','bHeading','bTerms','sId','sCompany','sName','sRole','sExtra','sContact','sAddress','matchColumn','normCase','normPunct','autoMatchOnUpload','autoFitEnabled','sheetPreset','printMode']
      .forEach(id => document.getElementById(id).addEventListener('input', renderAll));

    document.getElementById('logoInput').addEventListener('change', e => {
      const f = e.target.files[0]; if (!f) return;
      const r = new FileReader(); r.onload = () => { state.logoUrl = r.result; renderAll(); }; r.readAsDataURL(f);
    });
    document.getElementById('sPhoto').addEventListener('change', e => {
      const f = e.target.files[0]; if (!f) return;
      const r = new FileReader(); r.onload = () => { state.singlePhoto = r.result; renderAll(); }; r.readAsDataURL(f);
    });
    document.getElementById('manualRowPhotoInput').addEventListener('change', e => {
      const f = e.target.files[0]; if (!f || state.manualRowIndex === null) return;
      const r = new FileReader(); r.onload = () => { state.records[state.manualRowIndex].photo = r.result; renderAll(); }; r.readAsDataURL(f);
    });

    document.getElementById('excelInput').addEventListener('change', async e => {
      const f = e.target.files[0]; if (!f) return;
      const wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' });
      state.records = rows.map(row => ({
        id: row.ID || row.id || row.Emp_ID || '',
        company: row.Company || row.company || 'Neha Digital Print',
        name: row.Name || row.name || '',
        role: row.Designation || row.Role || row.role || '',
        extra: row.Extra || row.Dept || row.extra || '',
        contact: row.Contact || row.Phone || row.contact || '',
        address: row.Address || row.address || '',
        photo: ''
      }));
      renderAll();
    });

    document.getElementById('photoBundleInput').addEventListener('change', async e => {
      const files = [...e.target.files];
      for (const file of files) {
        if (file.name.toLowerCase().endsWith('.zip')) {
          const zip = await JSZip.loadAsync(await file.arrayBuffer());
          for (const [entryName, entry] of Object.entries(zip.files)) {
            if (entry.dir || !/\.(jpe?g|png|webp)$/i.test(entryName)) continue;
            const blob = await entry.async('blob');
            const url = await new Promise(res => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(blob); });
            state.photoMap.set(normKey(entryName.split('/').pop()), url);
          }
        } else if (file.type.startsWith('image/')) {
          const url = await new Promise(res => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(file); });
          state.photoMap.set(normKey(file.name), url);
        }
      }
      if (document.getElementById('autoMatchOnUpload').checked) rematchPhotos();
      renderAll();
    });

    document.getElementById('stressSampleBtn').addEventListener('click', () => {
      state.records = [
        { id: 'EMP-001', company: 'Neha Digital Print International Pvt Ltd', name: 'श्री हर्षवर्धन चंद्रशेखर देशमुख-मेहता', role: 'Senior Operations & Logistics Coordinator', extra: 'O+ • Admin', contact: '+91 70451 12099', address: 'Unit 312, 3rd Floor, Building No. 9, Jogani Industrial Premises, Chunabhatti, Mumbai 400022', photo: '' },
        { id: 'EMP-002', company: 'مؤسسة الطباعة الرقمية', name: 'محمد عبدالله المنصوري', role: 'Event Credential Lead', extra: 'AB+ • VIP', contact: '+971 50 000 0000', address: 'Business Bay, Sheikh Zayed Road, Dubai, UAE', photo: '' }
      ];
      renderAll();
    });

    document.getElementById('sampleXlsxBtn').addEventListener('click', () => {
      const ws = XLSX.utils.json_to_sheet(state.records);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'IDs');
      XLSX.writeFile(wb, 'neha-digital-print-sample.xlsx');
    });

    buildFieldControls();
    renderAll();
  </script>
</body>
</html>
