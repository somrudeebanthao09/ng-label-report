(() => {
  'use strict';

  // ============================================================
  // Configuration & Storage Keys
  // หาก Deploy Google Apps Script แล้ว สามารถนำ URL มาใส่ใน DEFAULT_GAS_URL ได้เลย
  // หรือใส่ผ่านปุ่ม "ตั้งค่าเชื่อม Sheet" บนหน้าเว็บ (จะบันทึกลง localStorage)
  // ============================================================
  const DEFAULT_GAS_URL = 'https://script.google.com/macros/s/AKfycbysAVWUU1gyyvTz98TQRu-L4Kice7ocDlHbk5ugRmlkG-NISh3N6c8of615dAyMns-pEg/exec';
  const STORAGE_KEYS = {
    GAS_URL: 'ng_report_gas_url',
    REPORTS: 'ng_report_local_records',
    PART_MASTER: 'ng_report_part_master',
    RECORDER_NAME: 'ng_report_recorder_name',
    RECORDERS: 'ng_report_recorders'
  };

  // Seed Part Master from user's label sample
  const INITIAL_PART_MASTER = {
    '6001ZZ00134': 'Terminal Lug&Screw 25A Assy'
  };

  // DOM Elements
  const els = {
    connectionBadge: document.getElementById('connectionBadge'),
    connectionText: document.getElementById('connectionText'),
    openSettingsBtn: document.getElementById('openSettingsBtn'),
    modeInBtn: document.getElementById('modeInBtn'),
    modeQaBtn: document.getElementById('modeQaBtn'),
    modeOutBtn: document.getElementById('modeOutBtn'),
    pendingQaOption: document.getElementById('pendingQaOption'),
    reworkOption: document.getElementById('reworkOption'),
    scrapOption: document.getElementById('scrapOption'),
    outLookupBanner: document.getElementById('outLookupBanner'),
    reworkSubText: document.getElementById('reworkSubText'),
    scrapSubText: document.getElementById('scrapSubText'),
    filterStatus: document.getElementById('filterStatus'),
    filterType: document.getElementById('filterType'),
    exportAllStatusBtn: document.getElementById('exportAllStatusBtn'),
    kpiPendingQa: document.getElementById('kpiPendingQa'),
    demoScanBtn: document.getElementById('demoScanBtn'),
    scanInput: document.getElementById('scanInput'),
    parseScanBtn: document.getElementById('parseScanBtn'),
    toggleCameraBtn: document.getElementById('toggleCameraBtn'),
    closeScannerBtn: document.getElementById('closeScannerBtn'),
    scannerModal: document.getElementById('scannerModal'),
    photoScanBtn: document.getElementById('photoScanBtn'),
    modalPhotoScanBtn: document.getElementById('modalPhotoScanBtn'),
    cameraPhotoInput: document.getElementById('cameraPhotoInput'),
    qrReaderWrapper: document.getElementById('qrReaderWrapper'),
    scanFeedback: document.getElementById('scanFeedback'),

    ngForm: document.getElementById('ngForm'),
    dateInput: document.getElementById('dateInput'),
    todayBtn: document.getElementById('todayBtn'),
    partInput: document.getElementById('partInput'),
    partSuggestList: document.getElementById('partSuggestList'),
    specInput: document.getElementById('specInput'),
    specSuggestList: document.getElementById('specSuggestList'),
    specAutoBadge: document.getElementById('specAutoBadge'),
    descInput: document.getElementById('descInput'),
    descSuggestList: document.getElementById('descSuggestList'),
    descAutoBadge: document.getElementById('descAutoBadge'),
    qtyInput: document.getElementById('qtyInput'),
    labelQtyHint: document.getElementById('labelQtyHint'),
    lotInput: document.getElementById('lotInput'),
    locationInput: document.getElementById('locationInput'),
    openPhotoCamBtn: document.getElementById('openPhotoCamBtn'),
    photoCountBadge: document.getElementById('photoCountBadge'),
    photoPreviewList: document.getElementById('photoPreviewList'),
    photoCamModal: document.getElementById('photoCamModal'),
    closePhotoCamBtn: document.getElementById('closePhotoCamBtn'),
    donePhotoCamBtn: document.getElementById('donePhotoCamBtn'),
    snapPhotoBtn: document.getElementById('snapPhotoBtn'),
    photoVideo: document.getElementById('photoVideo'),
    photoCanvas: document.getElementById('photoCanvas'),
    shutterFlash: document.getElementById('shutterFlash'),
    modalPhotoThumbs: document.getElementById('modalPhotoThumbs'),
    modalPhotoCount: document.getElementById('modalPhotoCount'),
    nativeMultiPhotoBtn: document.getElementById('nativeMultiPhotoBtn'),
    nativeMultiPhotoInput: document.getElementById('nativeMultiPhotoInput'),
    photoGalleryModal: document.getElementById('photoGalleryModal'),
    galleryMeta: document.getElementById('galleryMeta'),
    galleryGrid: document.getElementById('galleryGrid'),
    recordedBySelect: document.getElementById('recordedBySelect'),
    toggleAddRecorderBtn: document.getElementById('toggleAddRecorderBtn'),
    addRecorderRow: document.getElementById('addRecorderRow'),
    newRecorderInput: document.getElementById('newRecorderInput'),
    saveRecorderBtn: document.getElementById('saveRecorderBtn'),
    cancelRecorderBtn: document.getElementById('cancelRecorderBtn'),
    remarkInput: document.getElementById('remarkInput'),
    submitBtn: document.getElementById('submitBtn'),
    resetFormBtn: document.getElementById('resetFormBtn'),

    refreshBtn: document.getElementById('refreshBtn'),
    exportExcelBtn: document.getElementById('exportExcelBtn'),
    kpiTotalCount: document.getElementById('kpiTotalCount'),
    kpiRework: document.getElementById('kpiRework'),
    kpiScrap: document.getElementById('kpiScrap'),

    filterDateFrom: document.getElementById('filterDateFrom'),
    filterDateTo: document.getElementById('filterDateTo'),
    filterProblem: document.getElementById('filterProblem'),
    filterSearch: document.getElementById('filterSearch'),
    clearFiltersBtn: document.getElementById('clearFiltersBtn'),
    reportTableBody: document.getElementById('reportTableBody'),
    scanHistoryStatusFilter: document.getElementById('scanHistoryStatusFilter'),
    scanHistoryList: document.getElementById('scanHistoryList'),

    toast: document.getElementById('toast'),
    settingsModal: document.getElementById('settingsModal'),
    gasUrlInput: document.getElementById('gasUrlInput'),
    saveSettingsBtn: document.getElementById('saveSettingsBtn'),
    copyGasBtn: document.getElementById('copyGasBtn'),
    importKingdeeBtn: document.getElementById('importKingdeeBtn'),
    kingdeeFileInput: document.getElementById('kingdeeFileInput'),
    kingdeeStatus: document.getElementById('kingdeeStatus'),
    partMasterCountBadge: document.getElementById('partMasterCountBadge'),
    mobileNavBtns: document.querySelectorAll('.mobile-nav-btn'),
    mobileReportBadge: document.getElementById('mobileReportBadge'),
    panelViews: document.querySelectorAll('.panel-view')
  };

  let state = {
    mode: 'IN', // 'IN' or 'OUT'
    gasUrl: localStorage.getItem(STORAGE_KEYS.GAS_URL) || DEFAULT_GAS_URL,
    reports: loadJson(STORAGE_KEYS.REPORTS, []),
    partMaster: { ...INITIAL_PART_MASTER, ...loadJson(STORAGE_KEYS.PART_MASTER, {}) },
    recorders: mergeRecorders(['นิตยา'], loadJson(STORAGE_KEYS.RECORDERS, [])),
    photos: [],
    photoStream: null,
    qrScanner: null,
    cameraActive: false
  };

  function mergeRecorders(baseList, extraList) {
    const out = ['นิตยา'];
    const seen = new Set(out);
    [...(baseList || []), ...(extraList || [])].forEach(n => {
      const clean = String(n || '').trim();
      if (clean && !seen.has(clean)) {
        seen.add(clean);
        out.push(clean);
      }
    });
    return out;
  }

  function renderRecordersDropdown(preferName) {
    const currentVal = preferName || els.recordedBySelect.value || localStorage.getItem(STORAGE_KEYS.RECORDER_NAME) || 'นิตยา';
    els.recordedBySelect.innerHTML = state.recorders
      .map(name => `<option value="${escapeHtml(name)}">${escapeHtml(name)}</option>`)
      .join('');
    if (state.recorders.includes(currentVal)) {
      els.recordedBySelect.value = currentVal;
    } else {
      els.recordedBySelect.value = 'นิตยา';
    }
  }

  function loadJson(key, fallback) {
    try {
      const raw = localStorage.getItem(key);
      return raw ? JSON.parse(raw) : fallback;
    } catch {
      return fallback;
    }
  }

  function saveJson(key, value) {
    try {
      localStorage.setItem(key, JSON.stringify(value));
    } catch (e) {
      console.warn('localStorage save failed:', e);
    }
  }

  let toastTimer = null;
  function showToast(msg, type = 'info') {
    els.toast.textContent = msg;
    els.toast.className = `toast ${type === 'error' ? 'toast-error' : type === 'success' ? 'toast-success' : ''}`;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      els.toast.classList.add('hidden');
    }, 3500);
  }

  // ============================================================
  // QR / Label Parser
  // Supports:
  //   1) 6001ZZ00134*2026122101*11200*0001  (Part*Lot*Qty*Seq)
  //   2) Pipe / Semicolon / Comma separated: Part|Lot|Qty
  //   3) JSON string with part / lotNumber / qty / description
  // ============================================================
  function parseLabelCode(rawText) {
    const text = String(rawText || '').trim();
    if (!text) return null;

    if (text.startsWith('{')) {
      try {
        const obj = JSON.parse(text);
        return {
          part: String(obj.part || obj.materialCode || '').trim(),
          lotNumber: String(obj.lotNumber || obj.lot || '').trim(),
          qty: Number(obj.qty || obj.quantity || 0) || '',
          description: String(obj.description || obj.materialName || '').trim()
        };
      } catch {
        // fall through
      }
    }

    const delimiter = text.includes('*') ? '*' : text.includes('|') ? '|' : text.includes(';') ? ';' : null;
    if (delimiter) {
      const parts = text.split(delimiter).map(s => s.trim());
      if (parts.length >= 2) {
        const part = parts[0] || '';
        const lotNumber = parts[1] || '';
        const qtyNum = parts[2] ? Number(parts[2].replace(/[^\d.]/g, '')) : '';
        return {
          part,
          lotNumber,
          qty: Number.isFinite(qtyNum) && qtyNum > 0 ? qtyNum : '',
          description: parts[4] || ''
        };
      }
    }

    // Fallback: single token treated as Part code
    return {
      part: text,
      lotNumber: '',
      qty: '',
      description: ''
    };
  }

  function mergeClientPartMaster(baseMap, incomingMap) {
    const out = { ...INITIAL_PART_MASTER };
    const addEntry = (code, val) => {
      if (!val) return;
      const d = typeof val === 'string' ? val : String(val.d || val.description || '').trim();
      const s = typeof val === 'string' ? '' : String(val.s || val.specification || '').trim();
      const prev = out[code];
      const prevD = prev ? (typeof prev === 'string' ? prev : String(prev.d || '')) : '';
      const prevS = prev ? (typeof prev === 'string' ? '' : String(prev.s || '')) : '';
      out[code] = { d: d || prevD, s: s || prevS };
    };
    Object.entries(baseMap || {}).forEach(([k, v]) => addEntry(k, v));
    Object.entries(incomingMap || {}).forEach(([k, v]) => addEntry(k, v));
    return out;
  }

  function lookupPartInfo(partCode) {
    const clean = String(partCode || '').trim();
    if (!clean) return { description: '', specification: '' };
    let entry = state.partMaster[clean];
    if (!entry) {
      const upper = clean.toUpperCase();
      for (const [k, v] of Object.entries(state.partMaster)) {
        if (String(k).trim().toUpperCase() === upper) {
          entry = v;
          break;
        }
      }
    }
    if (!entry) return { description: '', specification: '' };
    if (typeof entry === 'string') return { description: entry, specification: '' };
    return {
      description: String(entry.d || entry.description || '').trim(),
      specification: String(entry.s || entry.specification || '').trim()
    };
  }

  function applyPartAutoFill(partCode, parsedDesc) {
    const info = lookupPartInfo(partCode);
    const finalDesc = parsedDesc || info.description;
    if (finalDesc) {
      els.descInput.value = finalDesc;
      els.descAutoBadge.classList.remove('hidden');
    } else {
      els.descAutoBadge.classList.add('hidden');
    }
    if (info.specification) {
      els.specInput.value = info.specification;
      els.specAutoBadge.classList.remove('hidden');
    } else {
      els.specAutoBadge.classList.add('hidden');
    }
  }

  function deriveStatus(type, problem) {
    if (type === 'OUT') {
      if (problem === 'Rework') return 'เอาออกไป Rework';
      if (problem === 'Scrap') return 'ขาย/ทิ้ง';
      return 'จ่ายออก';
    }
    if (problem === 'รอ QA Confirm') return 'รอ QA Confirm';
    if (problem === 'Rework') return 'รอ Rework';
    if (problem === 'Scrap') return 'รอขาย/ทิ้ง';
    return 'รอ QA Confirm';
  }

  function setMode(newMode) {
    state.mode = (newMode === 'OUT' || newMode === 'QA') ? newMode : 'IN';
    els.modeInBtn.classList.toggle('active', state.mode === 'IN');
    els.modeQaBtn.classList.toggle('active', state.mode === 'QA');
    els.modeOutBtn.classList.toggle('active', state.mode === 'OUT');

    els.submitBtn.classList.remove('btn-out-mode', 'btn-qa-mode');

    if (state.mode === 'QA') {
      els.pendingQaOption.classList.add('hidden');
      els.reworkOption.classList.remove('hidden');
      els.scrapOption.classList.remove('hidden');
      const qaRadio = els.ngForm.querySelector('input[name="problem"][value="รอ QA Confirm"]');
      if (qaRadio && qaRadio.checked) qaRadio.checked = false;
      els.reworkSubText.textContent = 'ยืนยันเป็น Rework (รอ Production)';
      els.scrapSubText.textContent = 'ยืนยันเป็น Scrap (พร้อมขาย/ทิ้ง)';
      els.submitBtn.textContent = '✅ บันทึกผล QA Confirm ลง Google Sheet';
      els.submitBtn.classList.add('btn-qa-mode');
      lookupExistingInRecord();
    } else if (state.mode === 'OUT') {
      els.pendingQaOption.classList.add('hidden');
      els.reworkOption.classList.remove('hidden');
      els.scrapOption.classList.remove('hidden');
      const qaRadio = els.ngForm.querySelector('input[name="problem"][value="รอ QA Confirm"]');
      if (qaRadio && qaRadio.checked) qaRadio.checked = false;
      els.reworkSubText.textContent = 'Production นำออกไป Rework';
      els.scrapSubText.textContent = 'ขาย / ทิ้ง (ถ่ายรูปหลักฐาน)';
      els.submitBtn.textContent = '📤 บันทึกออก (NG OUT) ลง Google Sheet';
      els.submitBtn.classList.add('btn-out-mode');
      lookupExistingInRecord();
    } else {
      els.pendingQaOption.classList.remove('hidden');
      els.reworkOption.classList.add('hidden');
      els.scrapOption.classList.add('hidden');
      const qaRadio = els.ngForm.querySelector('input[name="problem"][value="รอ QA Confirm"]');
      if (qaRadio) qaRadio.checked = true;
      els.submitBtn.textContent = '📥 บันทึกเข้า (NG IN) ลง Google Sheet';
      els.outLookupBanner.classList.add('hidden');
    }
  }

  // Lookup matching IN records when in QA or OUT mode (by Part + Lot, or Part)
  function lookupExistingInRecord() {
    if (state.mode !== 'OUT' && state.mode !== 'QA') {
      els.outLookupBanner.classList.add('hidden');
      return;
    }

    const part = els.partInput.value.trim().toUpperCase();
    const lot = els.lotInput.value.trim().toUpperCase();
    if (!part) {
      els.outLookupBanner.className = 'out-lookup-banner';
      els.outLookupBanner.innerHTML = state.mode === 'QA'
        ? '✅ <strong>โหมด QA Confirm:</strong> สแกน QR Code หรือเลือกจากตารางเพื่อยืนยัน Rework / Scrap'
        : '📤 <strong>โหมดบันทึกออก (OUT):</strong> สแกน QR Code เดิมเพื่อดึงข้อมูล + ถ่ายรูปหลักฐานขาออก';
      els.outLookupBanner.classList.remove('hidden');
      return;
    }

    const matching = state.reports.filter(r => {
      const rPart = String(r.part || '').trim().toUpperCase();
      const rLot = String(r.lotNumber || '').trim().toUpperCase();
      if (rPart !== part) return false;
      if (lot && rLot && rLot !== lot) return false;
      return true;
    });

    if (matching.length === 0) {
      els.outLookupBanner.className = 'out-lookup-banner out-lookup-warn';
      els.outLookupBanner.innerHTML = `⚠️ ไม่พบประวัติรับเข้า (IN) ของ <strong>${escapeHtml(els.partInput.value.trim())}</strong>${lot ? ` / Lot ${escapeHtml(els.lotInput.value.trim())}` : ''}`;
      els.outLookupBanner.classList.remove('hidden');
      return;
    }

    let inQty = 0;
    let outQty = 0;
    let latestIn = null;
    matching.forEach(r => {
      const t = String(r.type || 'IN').toUpperCase();
      const q = Number(r.qty) || 0;
      if (t === 'OUT') {
        outQty += q;
      } else {
        inQty += q;
        if (!latestIn) latestIn = r;
      }
    });

    const remaining = Math.max(0, inQty - outQty);
    if (latestIn) {
      if (latestIn.date && !els.dateInput.value) {
        els.dateInput.value = String(latestIn.date).slice(0, 10);
      }
      if (latestIn.specification && !els.specInput.value.trim()) {
        els.specInput.value = latestIn.specification;
        els.specAutoBadge.classList.remove('hidden');
      }
      if (latestIn.description && !els.descInput.value.trim()) {
        els.descInput.value = latestIn.description;
        els.descAutoBadge.classList.remove('hidden');
      }
      if (latestIn.lotNumber && !els.lotInput.value.trim()) {
        els.lotInput.value = latestIn.lotNumber;
      }
      if (latestIn.location && !els.locationInput.value.trim()) {
        els.locationInput.value = latestIn.location;
      }
      if (state.mode === 'OUT' && (latestIn.problem === 'Rework' || latestIn.problem === 'Scrap')) {
        const radio = els.ngForm.querySelector(`input[name="problem"][value="${latestIn.problem}"]`);
        if (radio) radio.checked = true;
      }
      if (remaining > 0) {
        els.qtyInput.value = remaining;
      }
    }

    const currStatus = latestIn ? (latestIn.status || deriveStatus('IN', latestIn.problem)) : 'รับเข้า';
    if (state.mode === 'OUT' && currStatus === 'รอ QA Confirm') {
      els.outLookupBanner.className = 'out-lookup-banner out-lookup-warn';
      els.outLookupBanner.innerHTML = `⚠️ รายการนี้ยังอยู่สถานะ <strong>รอ QA Confirm</strong> (จำนวน ${inQty.toLocaleString()}) — แนะนำให้ QA Confirm ก่อนนำออก`;
    } else {
      els.outLookupBanner.className = 'out-lookup-banner out-lookup-found';
      els.outLookupBanner.innerHTML = `
        ✅ <strong>พบข้อมูลเดิม (${escapeHtml(currStatus)}):</strong> รับเข้า <strong>${inQty.toLocaleString()}</strong> | ออกแล้ว <strong>${outQty.toLocaleString()}</strong> | คงเหลือ <strong class="remain-num">${remaining.toLocaleString()}</strong>
        ${latestIn && latestIn.remark ? `<div class="out-prev-remark">หมายเหตุเดิม: ${escapeHtml(latestIn.remark)}</div>` : ''}
      `;
    }
    els.outLookupBanner.classList.remove('hidden');
  }

  function applyParsedLabel(rawText) {
    const parsed = parseLabelCode(rawText);
    if (!parsed || !parsed.part) {
      showToast('ไม่พบข้อมูลที่สามารถอ่านได้จาก Label', 'error');
      return;
    }

    els.partInput.value = parsed.part;
    if (parsed.lotNumber) {
      els.lotInput.value = parsed.lotNumber;
    }

    // Lookup description & specification from Part Master
    applyPartAutoFill(parsed.part, parsed.description);

    if (parsed.qty) {
      els.qtyInput.value = parsed.qty;
      els.labelQtyHint.textContent = `(บน Label: ${parsed.qty.toLocaleString()})`;
      els.labelQtyHint.classList.remove('hidden');
    } else {
      els.labelQtyHint.classList.add('hidden');
    }

    if (state.mode === 'OUT' || state.mode === 'QA') {
      lookupExistingInRecord();
    }

    els.scanFeedback.textContent = `สแกนสำเร็จ: ${parsed.part}${parsed.lotNumber ? ' / Lot ' + parsed.lotNumber : ''}`;
    const scanBox = document.querySelector('.scan-box');
    if (scanBox) {
      scanBox.classList.remove('scan-success-pulse');
      void scanBox.offsetWidth;
      scanBox.classList.add('scan-success-pulse');
    }
    showToast(`ดึงข้อมูล Label สำเร็จ: ${parsed.part}`, 'success');

    // Focus QTY or Date so user can adjust NG QTY / Date quickly
    if (!els.dateInput.value) {
      els.dateInput.focus();
    } else {
      els.qtyInput.focus();
      els.qtyInput.select();
    }
  }

  // ============================================================
  // Multi-Photo Evidence Camera Popup (No Save to Phone)
  // ============================================================
  function renderPhotoPreviews() {
    const count = state.photos.length;
    if (els.photoCountBadge) {
      els.photoCountBadge.textContent = `${count} รูป`;
      els.photoCountBadge.classList.toggle('hidden', count === 0);
    }
    if (els.modalPhotoCount) {
      els.modalPhotoCount.textContent = String(count);
    }

    const buildThumbsHtml = () => state.photos.map((src, idx) => `
      <div class="photo-thumb-item">
        <img src="${src}" alt="Evidence ${idx + 1}" />
        <button type="button" class="photo-remove-btn" data-remove-photo="${idx}" title="ลบรูปนี้">✕</button>
      </div>
    `).join('');

    if (els.photoPreviewList) {
      els.photoPreviewList.classList.toggle('hidden', count === 0);
      els.photoPreviewList.innerHTML = buildThumbsHtml();
      els.photoPreviewList.querySelectorAll('[data-remove-photo]').forEach(btn => {
        btn.addEventListener('click', () => {
          const i = Number(btn.dataset.removePhoto);
          state.photos.splice(i, 1);
          renderPhotoPreviews();
        });
      });
    }

    if (els.modalPhotoThumbs) {
      els.modalPhotoThumbs.innerHTML = buildThumbsHtml();
      els.modalPhotoThumbs.querySelectorAll('[data-remove-photo]').forEach(btn => {
        btn.addEventListener('click', () => {
          const i = Number(btn.dataset.removePhoto);
          state.photos.splice(i, 1);
          renderPhotoPreviews();
        });
      });
    }
  }

  async function openPhotoCamera() {
    els.photoCamModal.classList.remove('hidden');
    document.body.style.overflow = 'hidden';
    renderPhotoPreviews();

    if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
      showToast('เบราว์เซอร์ไม่รองรับกล้อง Live กดปุ่ม "เปิดกล้องมือถือถ่าย" ด้านล่างแทนได้ครับ', 'error');
      return;
    }

    try {
      state.photoStream = await navigator.mediaDevices.getUserMedia({
        video: { facingMode: 'environment', width: { ideal: 1280 }, height: { ideal: 720 } },
        audio: false
      });
      els.photoVideo.srcObject = state.photoStream;
    } catch (err) {
      console.error('Photo camera error:', err);
      showToast('เปิดกล้อง Live ไม่ได้ กดปุ่ม "เปิดกล้องมือถือถ่าย" ด้านล่างแทนได้ครับ', 'error');
    }
  }

  function closePhotoCamera() {
    if (state.photoStream) {
      state.photoStream.getTracks().forEach(t => t.stop());
      state.photoStream = null;
    }
    els.photoVideo.srcObject = null;
    els.photoCamModal.classList.add('hidden');
    document.body.style.overflow = '';
  }

  function snapPhotoFromVideo() {
    const video = els.photoVideo;
    if (!video || !video.videoWidth) {
      showToast('กล้องยังไม่พร้อม กรุณารอสักครู่หรือใช้ปุ่มกล้องมือถือ', 'error');
      return;
    }
    const maxW = 960;
    const scale = Math.min(1, maxW / video.videoWidth);
    const w = Math.round(video.videoWidth * scale);
    const h = Math.round(video.videoHeight * scale);
    els.photoCanvas.width = w;
    els.photoCanvas.height = h;
    const ctx = els.photoCanvas.getContext('2d');
    ctx.drawImage(video, 0, 0, w, h);
    const dataUrl = els.photoCanvas.toDataURL('image/jpeg', 0.65);
    state.photos.push(dataUrl);
    renderPhotoPreviews();

    els.shutterFlash.classList.remove('hidden');
    setTimeout(() => els.shutterFlash.classList.add('hidden'), 140);
    showToast(`ถ่ายรูปที่ ${state.photos.length} สำเร็จ`, 'success');
  }

  function compressImageFile(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => {
        const img = new Image();
        img.onload = () => {
          const maxW = 960;
          const scale = Math.min(1, maxW / img.width);
          const w = Math.round(img.width * scale);
          const h = Math.round(img.height * scale);
          els.photoCanvas.width = w;
          els.photoCanvas.height = h;
          const ctx = els.photoCanvas.getContext('2d');
          ctx.drawImage(img, 0, 0, w, h);
          resolve(els.photoCanvas.toDataURL('image/jpeg', 0.65));
        };
        img.onerror = reject;
        img.src = reader.result;
      };
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
  }

  async function handleNativeMultiPhotos(fileList) {
    const files = Array.from(fileList || []);
    if (!files.length) return;
    for (const f of files) {
      try {
        const dataUrl = await compressImageFile(f);
        state.photos.push(dataUrl);
      } catch {
        // skip unreadable file
      }
    }
    els.nativeMultiPhotoInput.value = '';
    renderPhotoPreviews();
    showToast(`เพิ่มรูปหลักฐานแล้ว (รวม ${state.photos.length} รูป)`, 'success');
  }

  // ============================================================
  // Camera QR Scanner (html5-qrcode)
  // ============================================================
  async function toggleCamera() {
    if (typeof Html5Qrcode === 'undefined') {
      showToast('กำลังโหลดตัวสแกนกล้อง กรุณาลองใหม่อีกครั้ง', 'error');
      return;
    }

    if (state.cameraActive && state.qrScanner) {
      await stopCamera();
      return;
    }

    els.scannerModal.classList.remove('hidden');
    document.body.style.overflow = 'hidden';
    els.toggleCameraBtn.textContent = 'กำลังเปิดกล้อง...';
    state.qrScanner = new Html5Qrcode('qrReader', {
      experimentalFeatures: { useBarCodeDetectorIfSupported: true }
    });

    try {
      await state.qrScanner.start(
        { facingMode: 'environment' },
        {
          fps: 15,
          qrbox: (vw, vh) => {
            const size = Math.floor(Math.min(vw, vh) * 0.78);
            return { width: size, height: size };
          },
          videoConstraints: {
            facingMode: 'environment',
            width: { ideal: 1280 },
            height: { ideal: 720 }
          }
        },
        (decodedText) => {
          els.scanInput.value = decodedText;
          applyParsedLabel(decodedText);
          stopCamera();
        },
        () => {
          // ignore per-frame scan misses
        }
      );
      state.cameraActive = true;
    } catch (err) {
      console.error('Camera start error:', err);
      showToast('เปิดกล้อง Live ไม่ได้ ลองกดปุ่ม "ถ่ายรูปสแกน (กล้องมือถือ)" แทนได้ครับ', 'error');
      await stopCamera();
    }
  }

  async function handlePhotoScan(file) {
    if (!file) return;
    if (typeof Html5Qrcode === 'undefined') {
      showToast('กำลังโหลดตัวสแกน QR กรุณาลองใหม่อีกครั้ง', 'error');
      return;
    }

    els.photoScanBtn.disabled = true;
    els.photoScanBtn.textContent = 'กำลังอ่าน QR...';
    const fileScanner = new Html5Qrcode('qrFileDecoder');
    try {
      const decodedText = await fileScanner.scanFile(file, false);
      els.scanInput.value = decodedText;
      applyParsedLabel(decodedText);
    } catch (err) {
      console.error('Photo QR decode error:', err);
      showToast('ไม่พบ QR Code ในภาพ ลองถ่ายให้ชัดและเห็นกรอบ QR ครบทั้ง 4 มุม', 'error');
    } finally {
      try {
        fileScanner.clear();
      } catch {
        // ignore
      }
      els.cameraPhotoInput.value = '';
      els.photoScanBtn.disabled = false;
      els.photoScanBtn.textContent = '📷 กดเพื่อสแกน Label ด้วยกล้อง';
    }
  }

  async function stopCamera() {
    if (state.qrScanner && state.cameraActive) {
      try {
        await state.qrScanner.stop();
        state.qrScanner.clear();
      } catch {
        // ignore
      }
    }
    state.cameraActive = false;
    state.qrScanner = null;
    els.scannerModal.classList.add('hidden');
    document.body.style.overflow = '';
    els.toggleCameraBtn.textContent = '📷 เปิดกล้องสแกน Label (Popup)';
  }

  // ============================================================
  // Google Apps Script Sync
  // ============================================================
  function updateConnectionUI() {
    if (state.gasUrl) {
      els.connectionBadge.className = 'status-pill status-connected';
      els.connectionText.textContent = 'เชื่อมต่อ Google Sheet แล้ว';
    } else {
      els.connectionBadge.className = 'status-pill status-local';
      els.connectionText.textContent = 'Local Mode (ยังไม่เชื่อม Sheet)';
    }
    if (els.partMasterCountBadge) {
      const count = Object.keys(state.partMaster).length;
      els.partMasterCountBadge.textContent = `${count.toLocaleString()} รายการ`;
    }
  }

  async function fetchFromGoogleSheet(skipMaster = false) {
    if (!state.gasUrl) {
      renderTable();
      return;
    }

    els.refreshBtn.disabled = true;
    els.refreshBtn.textContent = 'กำลังโหลด...';
    try {
      const sep = state.gasUrl.includes('?') ? '&' : '?';
      const url = skipMaster ? `${state.gasUrl}${sep}skipMaster=1` : state.gasUrl;
      const res = await fetch(url, { method: 'GET' });
      const data = await res.json();
      if (data.status === 'ok') {
        state.reports = Array.isArray(data.reports) ? data.reports : [];
        if (data.partMaster && typeof data.partMaster === 'object') {
          state.partMaster = mergeClientPartMaster(state.partMaster, data.partMaster);
          saveJson(STORAGE_KEYS.PART_MASTER, state.partMaster);
          updateConnectionUI();
          // Backfill Description & Specification if user already scanned a Part while sheet was loading
          const currentPart = els.partInput.value.trim();
          if (currentPart && (!els.descInput.value.trim() || !els.specInput.value.trim())) {
            applyPartAutoFill(currentPart);
          }
        }
        if (Array.isArray(data.recorders)) {
          state.recorders = mergeRecorders(data.recorders, state.recorders);
          saveJson(STORAGE_KEYS.RECORDERS, state.recorders);
          renderRecordersDropdown();
        }
        saveJson(STORAGE_KEYS.REPORTS, state.reports);
        renderTable();
        showToast('ซิงค์ข้อมูลจาก Google Sheet เรียบร้อย', 'success');
      } else {
        throw new Error(data.message || 'Unknown error');
      }
    } catch (err) {
      console.error('Fetch error:', err);
      showToast('โหลดข้อมูลจาก Google Sheet ไม่สำเร็จ (แสดงข้อมูลล่าสุดในเครื่อง)', 'error');
      renderTable();
    } finally {
      els.refreshBtn.disabled = false;
      els.refreshBtn.textContent = 'รีเฟรชข้อมูล';
    }
  }

  async function submitToGoogleSheet(payload) {
    const existingInfo = lookupPartInfo(payload.part);
    payload.isNewPart = !existingInfo.description && !existingInfo.specification;

    // Save Part Master locally
    if (payload.part && (payload.description || payload.specification)) {
      state.partMaster[payload.part] = { d: payload.description, s: payload.specification };
      saveJson(STORAGE_KEYS.PART_MASTER, state.partMaster);
    }

    if (!state.gasUrl) {
      state.reports.unshift({ ...payload, recordedAt: new Date().toISOString() });
      saveJson(STORAGE_KEYS.REPORTS, state.reports);
      renderTable();
      showToast('บันทึกในเครื่องแล้ว (ตั้งค่าเชื่อม Google Sheet เพื่อส่งขึ้นคลาวด์)', 'success');
      return true;
    }

    els.submitBtn.disabled = true;
    els.submitBtn.textContent = 'กำลังบันทึก...';
    try {
      const res = await fetch(state.gasUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(payload)
      });
      const data = await res.json();
      if (data.status === 'ok') {
        state.reports.unshift(data.row || payload);
        saveJson(STORAGE_KEYS.REPORTS, state.reports);
        renderTable();
        showToast('บันทึกลง Google Sheet สำเร็จ!', 'success');
        return true;
      }
      throw new Error(data.message || 'Save failed');
    } catch (err) {
      console.error('Submit error:', err);
      showToast('ส่งข้อมูลไป Google Sheet ไม่สำเร็จ: ' + err.message, 'error');
      return false;
    } finally {
      els.submitBtn.disabled = false;
      els.submitBtn.textContent = 'บันทึกข้อมูลลง Google Sheet';
    }
  }

  // ============================================================
  // Filtering, Table Rendering & KPIs
  // ============================================================
  function getFilteredReports() {
    const from = els.filterDateFrom.value;
    const to = els.filterDateTo.value;
    const statusFilter = els.filterStatus ? els.filterStatus.value : 'ALL';
    const typeFilter = els.filterType ? els.filterType.value : 'ALL';
    const prob = els.filterProblem.value;
    const query = els.filterSearch.value.trim().toLowerCase();

    return state.reports.filter(row => {
      const rowDate = String(row.date || '').slice(0, 10);
      const rowType = String(row.type || 'IN').toUpperCase() === 'OUT' ? 'OUT' : 'IN';
      const rowStatus = row.status || deriveStatus(rowType, row.problem);
      if (from && rowDate < from) return false;
      if (to && rowDate > to) return false;
      if (statusFilter !== 'ALL') {
        if (statusFilter === 'ออกบางส่วน') {
          if (!rowStatus.includes('ออกบางส่วน')) return false;
        } else if (rowStatus !== statusFilter) {
          return false;
        }
      }
      if (typeFilter !== 'ALL' && rowType !== typeFilter) return false;
      if (prob !== 'ALL' && row.problem !== prob) return false;
      if (query) {
        const hay = `${row.part} ${row.specification || ''} ${row.description} ${row.lotNumber} ${row.location || ''} ${row.remark} ${row.recordedBy || ''} ${rowStatus}`.toLowerCase();
        if (!hay.includes(query)) return false;
      }
      return true;
    });
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function extractPhotoUrls(photoUrlStr) {
    if (!photoUrlStr) return [];
    return String(photoUrlStr)
      .split(/[\s,]+/)
      .map(s => s.trim())
      .filter(s => s.startsWith('http'));
  }

  function toDriveThumbUrl(url) {
    const m = String(url).match(/\/d\/([a-zA-Z0-9_-]+)/) || String(url).match(/[?&]id=([a-zA-Z0-9_-]+)/);
    if (m && m[1]) {
      return `https://drive.google.com/thumbnail?id=${m[1]}&sz=w1200`;
    }
    return url;
  }

  function openPhotoGallery(row) {
    const urls = extractPhotoUrls(row.photoUrl);
    els.galleryMeta.innerHTML = `
      <div><strong>Part:</strong> <span class="input-mono">${escapeHtml(row.part || '-')}</span> ${row.specification ? `(${escapeHtml(row.specification)})` : ''}</div>
      <div><strong>Description:</strong> ${escapeHtml(row.description || '-')}</div>
      <div><strong>Date:</strong> ${escapeHtml(row.date || '-')} • <strong>QTY:</strong> ${(Number(row.qty) || 0).toLocaleString()} • <strong>Location:</strong> ${escapeHtml(row.location || '-')}</div>
    `;

    if (urls.length === 0) {
      els.galleryGrid.innerHTML = '<p class="muted">ไม่มีรูปหลักฐาน</p>';
    } else {
      els.galleryGrid.innerHTML = urls.map((u, idx) => {
        const isFolder = u.includes('/folders/');
        if (isFolder) {
          return `
            <div class="gallery-folder-card">
              <p class="muted">รูปถูกเก็บไว้ในโฟลเดอร์ Google Drive</p>
              <a href="${escapeHtml(u)}" target="_blank" rel="noopener noreferrer" class="btn btn-primary btn-sm">เปิดโฟลเดอร์รูปใน Google Drive</a>
            </div>
          `;
        }
        const thumb = toDriveThumbUrl(u);
        return `
          <div class="gallery-item">
            <a href="${escapeHtml(u)}" target="_blank" rel="noopener noreferrer" title="คลิกเพื่อดูรูปเต็มใน Google Drive">
              <img src="${escapeHtml(thumb)}" alt="Evidence ${idx + 1}" loading="lazy" />
            </a>
            <div class="gallery-item-foot">
              <span>รูปที่ ${idx + 1}</span>
              <a href="${escapeHtml(u)}" target="_blank" rel="noopener noreferrer" class="btn btn-outline btn-xs">เปิดใน Drive</a>
            </div>
          </div>
        `;
      }).join('');
    }

    els.photoGalleryModal.classList.remove('hidden');
  }

  function renderTable() {
    const rows = getFilteredReports();

    let totalQty = 0;
    let qaCount = 0;
    let qaQty = 0;
    let reworkWaitQty = 0;
    let reworkOutQty = 0;
    let scrapWaitQty = 0;
    let scrapOutQty = 0;

    rows.forEach(r => {
      const q = Number(r.qty) || 0;
      const rowType = String(r.type || 'IN').toUpperCase() === 'OUT' ? 'OUT' : 'IN';
      const st = r.status || deriveStatus(rowType, r.problem);
      totalQty += q;
      if (st === 'รอ QA Confirm') {
        qaCount++;
        qaQty += q;
      } else if (r.problem === 'Rework') {
        if (rowType === 'OUT') reworkOutQty += q;
        else reworkWaitQty += q;
      } else if (r.problem === 'Scrap') {
        if (rowType === 'OUT') scrapOutQty += q;
        else scrapWaitQty += q;
      }
    });

    els.kpiTotalCount.textContent = `${rows.length.toLocaleString()} / ${totalQty.toLocaleString()}`;
    if (els.kpiPendingQa) {
      els.kpiPendingQa.textContent = `${qaCount.toLocaleString()} / ${qaQty.toLocaleString()}`;
    }
    els.kpiRework.textContent = `${reworkWaitQty.toLocaleString()} / ${reworkOutQty.toLocaleString()}`;
    els.kpiScrap.textContent = `${scrapWaitQty.toLocaleString()} / ${scrapOutQty.toLocaleString()}`;
    if (els.mobileReportBadge) {
      els.mobileReportBadge.textContent = rows.length.toLocaleString();
    }

    if (rows.length === 0) {
      els.reportTableBody.innerHTML = '<tr><td colspan="12" class="empty-cell">ยังไม่มีข้อมูล NG ที่ตรงกับตัวกรอง</td></tr>';
      return;
    }

    els.reportTableBody.innerHTML = rows.map((r, idx) => {
      const rowType = String(r.type || 'IN').toUpperCase() === 'OUT' ? 'OUT' : 'IN';
      const typeTag = rowType === 'OUT' ? 'tag-out' : 'tag-in';
      const statusText = r.status || deriveStatus(rowType, r.problem);
      const tagClass = statusText === 'รอ QA Confirm' ? 'tag-qa' : r.problem === 'Scrap' ? 'tag-scrap' : r.problem === 'Rework' ? 'tag-rework' : '';
      const qaActionBtn = statusText === 'รอ QA Confirm'
        ? ` <button type="button" class="btn btn-qa-mini btn-xs" data-qa-row="${idx}">Confirm</button>`
        : '';
      const urls = extractPhotoUrls(r.photoUrl);
      const photoLink = urls.length > 0
        ? `<button type="button" class="btn btn-outline btn-xs" data-view-photos="${idx}">📸 ดูรูป (${urls.length})</button>`
        : '-';
      const delay = Math.min(idx * 35, 350);
      return `
        <tr style="animation-delay: ${delay}ms">
          <td data-label="Type"><span class="tag ${typeTag}">${rowType}</span></td>
          <td data-label="Date">${escapeHtml(r.date)}</td>
          <td data-label="Part" class="input-mono">${escapeHtml(r.part)}</td>
          <td data-label="Specification">${escapeHtml(r.specification || '-')}</td>
          <td data-label="Description">${escapeHtml(r.description)}</td>
          <td data-label="QTY" class="num">${(Number(r.qty) || 0).toLocaleString()}</td>
          <td data-label="Lot Number" class="input-mono">${escapeHtml(r.lotNumber)}</td>
          <td data-label="Location">${escapeHtml(r.location || '-')}</td>
          <td data-label="Problem / สถานะ">${tagClass ? `<span class="tag ${tagClass}">${escapeHtml(statusText)}</span>` : escapeHtml(statusText || '-')}${qaActionBtn}</td>
          <td data-label="Remark">${escapeHtml(r.remark || '-')}</td>
          <td data-label="ผู้บันทึก">${escapeHtml(r.recordedBy || '-')}</td>
          <td data-label="รูป">${photoLink}</td>
        </tr>
      `;
    }).join('');

    els.reportTableBody.querySelectorAll('[data-view-photos]').forEach(btn => {
      btn.addEventListener('click', () => {
        const i = Number(btn.dataset.viewPhotos);
        if (rows[i]) openPhotoGallery(rows[i]);
      });
    });

    els.reportTableBody.querySelectorAll('[data-qa-row]').forEach(btn => {
      btn.addEventListener('click', () => {
        const i = Number(btn.dataset.qaRow);
        const row = rows[i];
        if (!row) return;
        startQaConfirmForRow(row);
      });
    });

    renderScanHistory();
  }

  function startQaConfirmForRow(row) {
    setMode('QA');
    els.dateInput.value = String(row.date || '').slice(0, 10);
    els.partInput.value = row.part || '';
    els.specInput.value = row.specification || '';
    els.descInput.value = row.description || '';
    els.qtyInput.value = row.qty || '';
    els.lotInput.value = row.lotNumber || '';
    els.locationInput.value = row.location || '';
    lookupExistingInRecord();
    els.mobileNavBtns.forEach(b => b.classList.toggle('active', b.dataset.tab === 'panelScan'));
    els.panelViews.forEach(p => p.classList.toggle('active-panel', p.id === 'panelScan'));
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function renderScanHistory() {
    if (!els.scanHistoryList) return;
    const statusFilter = els.scanHistoryStatusFilter ? els.scanHistoryStatusFilter.value : 'ALL';
    const filtered = state.reports.filter(r => {
      const rowType = String(r.type || 'IN').toUpperCase() === 'OUT' ? 'OUT' : 'IN';
      const st = r.status || deriveStatus(rowType, r.problem);
      if (statusFilter === 'ALL') return true;
      if (statusFilter === 'ออกบางส่วน') return st.includes('ออกบางส่วน');
      return st === statusFilter;
    });

    const latest = filtered.slice(0, 15);
    if (latest.length === 0) {
      els.scanHistoryList.innerHTML = '<p class="muted">ไม่มีรายการในสถานะนี้</p>';
      return;
    }

    els.scanHistoryList.innerHTML = latest.map((r, idx) => {
      const rowType = String(r.type || 'IN').toUpperCase() === 'OUT' ? 'OUT' : 'IN';
      const typeTag = rowType === 'OUT' ? 'tag-out' : 'tag-in';
      const st = r.status || deriveStatus(rowType, r.problem);
      const tagClass = st === 'รอ QA Confirm' ? 'tag-qa' : r.problem === 'Scrap' ? 'tag-scrap' : r.problem === 'Rework' ? 'tag-rework' : '';
      const urls = extractPhotoUrls(r.photoUrl);
      const photoBtn = urls.length > 0
        ? `<button type="button" class="btn btn-outline btn-xs" data-hist-photo="${idx}">📸 ดูรูป (${urls.length})</button>`
        : '';
      const qaBtn = st === 'รอ QA Confirm'
        ? `<button type="button" class="btn btn-qa-mini btn-xs" data-hist-qa="${idx}">Confirm</button>`
        : '';

      return `
        <div class="history-card">
          <div class="history-card-top">
            <div class="history-badges">
              <span class="tag ${typeTag}">${rowType}</span>
              ${tagClass ? `<span class="tag ${tagClass}">${escapeHtml(st)}</span>` : `<span>${escapeHtml(st)}</span>`}
            </div>
            <span class="history-date">${escapeHtml(r.date)}</span>
          </div>
          <div class="history-card-main">
            <strong class="input-mono">${escapeHtml(r.part || '-')}</strong>
            ${r.specification ? `<span class="suggest-spec">${escapeHtml(r.specification)}</span>` : ''}
            <span class="history-qty">QTY: ${(Number(r.qty) || 0).toLocaleString()}</span>
          </div>
          ${r.description ? `<div class="history-desc">${escapeHtml(r.description)}</div>` : ''}
          <div class="history-card-foot">
            <span class="muted">Lot: ${escapeHtml(r.lotNumber || '-')}${r.location ? ` • ${escapeHtml(r.location)}` : ''}${r.recordedBy ? ` • ${escapeHtml(r.recordedBy)}` : ''}</span>
            <div class="history-actions">
              ${qaBtn}
              ${photoBtn}
            </div>
          </div>
        </div>
      `;
    }).join('');

    els.scanHistoryList.querySelectorAll('[data-hist-photo]').forEach(btn => {
      btn.addEventListener('click', () => {
        const i = Number(btn.dataset.histPhoto);
        if (latest[i]) openPhotoGallery(latest[i]);
      });
    });

    els.scanHistoryList.querySelectorAll('[data-hist-qa]').forEach(btn => {
      btn.addEventListener('click', () => {
        const i = Number(btn.dataset.histQa);
        if (latest[i]) startQaConfirmForRow(latest[i]);
      });
    });
  }

  // ============================================================
  // Export Excel (.xlsx)
  // ============================================================
  function mapRowsForExcel(rows) {
    return rows.map(r => {
      const rowType = String(r.type || 'IN').toUpperCase() === 'OUT' ? 'OUT' : 'IN';
      return {
        'Type': rowType,
        'Date': r.date || '',
        'Part': r.part || '',
        'Specification': r.specification || '',
        'Description': r.description || '',
        'QTY': Number(r.qty) || 0,
        'Lot Number': r.lotNumber || '',
        'Location': r.location || '',
        'Problem': r.problem || '',
        'Status': r.status || deriveStatus(rowType, r.problem),
        'Remark': r.remark || '',
        'Recorded By': r.recordedBy || '',
        'Photo URL': r.photoUrl || ''
      };
    });
  }

  function makeExcelSheet(rows) {
    const ws = XLSX.utils.json_to_sheet(mapRowsForExcel(rows));
    ws['!cols'] = [
      { wch: 8 }, { wch: 13 }, { wch: 16 }, { wch: 22 }, { wch: 30 },
      { wch: 10 }, { wch: 16 }, { wch: 16 }, { wch: 14 }, { wch: 18 },
      { wch: 24 }, { wch: 18 }, { wch: 34 }
    ];
    return ws;
  }

  function exportToExcel() {
    if (typeof XLSX === 'undefined') {
      showToast('กำลังโหลดไลบรารี Excel กรุณาลองใหม่อีกครั้ง', 'error');
      return;
    }
    const rows = getFilteredReports();
    if (rows.length === 0) {
      showToast('ไม่มีข้อมูลสำหรับส่งออก Excel', 'error');
      return;
    }
    const wb = XLSX.utils.book_new();
    const st = els.filterStatus ? els.filterStatus.value : 'ALL';
    const sheetName = st === 'ALL' ? 'NG_Report' : st.replace(/[\\/:*?[\]]/g, '_').slice(0, 31);
    XLSX.utils.book_append_sheet(wb, makeExcelSheet(rows), sheetName);
    const todayStr = new Date().toISOString().slice(0, 10);
    const fileTag = st === 'ALL' ? '' : '_' + st.replace(/[\\/:*?[\]\s]/g, '_');
    XLSX.writeFile(wb, `NG_Report${fileTag}_${todayStr}.xlsx`);
    showToast(`ส่งออกไฟล์ Excel สำเร็จ (${rows.length} รายการ)`, 'success');
  }

  function exportAllStatusesExcel() {
    if (typeof XLSX === 'undefined') {
      showToast('กำลังโหลดไลบรารี Excel กรุณาลองใหม่อีกครั้ง', 'error');
      return;
    }
    if (state.reports.length === 0) {
      showToast('ไม่มีข้อมูลสำหรับส่งออก Excel', 'error');
      return;
    }
    const wb = XLSX.utils.book_new();
    const groups = [
      { name: 'ทั้งหมด', filter: () => true },
      { name: 'รอ_QA_Confirm', filter: (r, st) => st === 'รอ QA Confirm' },
      { name: 'รอ_Rework', filter: (r, st) => st === 'รอ Rework' },
      { name: 'เอาออกไป_Rework', filter: (r, st) => st === 'เอาออกไป Rework' },
      { name: 'รอขาย_ทิ้ง', filter: (r, st) => st === 'รอขาย/ทิ้ง' },
      { name: 'ขาย_ทิ้ง', filter: (r, st) => st === 'ขาย/ทิ้ง' }
    ];
    groups.forEach(g => {
      const subset = state.reports.filter(r => {
        const rowType = String(r.type || 'IN').toUpperCase() === 'OUT' ? 'OUT' : 'IN';
        const st = r.status || deriveStatus(rowType, r.problem);
        return g.filter(r, st);
      });
      if (subset.length > 0) {
        XLSX.utils.book_append_sheet(wb, makeExcelSheet(subset), g.name);
      }
    });
    const todayStr = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `NG_Report_By_Status_${todayStr}.xlsx`);
    showToast('ส่งออกไฟล์แยกชีททุกสถานะสำเร็จ!', 'success');
  }

  // ============================================================
  // Event Listeners
  // ============================================================
  els.parseScanBtn.addEventListener('click', () => applyParsedLabel(els.scanInput.value));
  els.scanInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      applyParsedLabel(els.scanInput.value);
    }
  });

  els.demoScanBtn.addEventListener('click', () => {
    const sample = '6001ZZ00134*2026122101*11200*0001';
    els.scanInput.value = sample;
    applyParsedLabel(sample);
  });

  els.toggleCameraBtn.addEventListener('click', toggleCamera);
  els.closeScannerBtn.addEventListener('click', stopCamera);
  els.photoScanBtn.addEventListener('click', () => els.cameraPhotoInput.click());
  els.modalPhotoScanBtn.addEventListener('click', async () => {
    await stopCamera();
    els.cameraPhotoInput.click();
  });
  els.cameraPhotoInput.addEventListener('change', (e) => {
    const file = e.target.files && e.target.files[0];
    if (file) {
      handlePhotoScan(file);
    }
  });

  els.todayBtn.addEventListener('click', () => {
    const now = new Date();
    const localDate = new Date(now.getTime() - now.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
    els.dateInput.value = localDate;
  });

  // ============================================================
  // Smart Autocomplete Search (Part / Specification / Description)
  // ============================================================
  function searchPartMaster(query, limit = 25) {
    const q = String(query || '').trim().toLowerCase();
    if (!q) return [];
    const results = [];
    for (const [code, entry] of Object.entries(state.partMaster)) {
      const desc = typeof entry === 'string' ? entry : String(entry.d || entry.description || '');
      const spec = typeof entry === 'string' ? '' : String(entry.s || entry.specification || '');
      const cLow = code.toLowerCase();
      const sLow = spec.toLowerCase();
      const dLow = desc.toLowerCase();
      if (cLow.includes(q) || sLow.includes(q) || dLow.includes(q)) {
        // Prioritize exact prefix match on code or spec
        const score = (cLow.startsWith(q) || sLow.startsWith(q)) ? 0 : 1;
        results.push({ code, spec, desc, score });
      }
    }
    results.sort((a, b) => a.score - b.score || a.code.localeCompare(b.code));
    return results.slice(0, limit);
  }

  function hideAllSuggestLists() {
    [els.partSuggestList, els.specSuggestList, els.descSuggestList].forEach(el => {
      if (el) el.classList.add('hidden');
    });
  }

  function selectSuggestion(item) {
    els.partInput.value = item.code;
    els.specInput.value = item.spec || '';
    els.descInput.value = item.desc || '';
    els.specAutoBadge.classList.toggle('hidden', !item.spec);
    els.descAutoBadge.classList.toggle('hidden', !item.desc);
    hideAllSuggestLists();
    if (state.mode === 'OUT' || state.mode === 'QA') {
      lookupExistingInRecord();
    }
  }

  function attachAutocomplete(inputEl, listEl) {
    if (!inputEl || !listEl) return;

    const renderList = () => {
      const q = inputEl.value.trim();
      if (q.length < 1) {
        listEl.classList.add('hidden');
        return;
      }
      const matches = searchPartMaster(q, 25);
      if (matches.length === 0) {
        listEl.classList.add('hidden');
        return;
      }
      listEl.innerHTML = matches.map((m, i) => `
        <button type="button" class="suggest-item" data-idx="${i}">
          <div class="suggest-top">
            <span class="suggest-code">${escapeHtml(m.code)}</span>
            ${m.spec ? `<span class="suggest-spec">${escapeHtml(m.spec)}</span>` : ''}
          </div>
          ${m.desc ? `<div class="suggest-desc">${escapeHtml(m.desc)}</div>` : ''}
        </button>
      `).join('');

      listEl.querySelectorAll('.suggest-item').forEach((btn, idx) => {
        btn.addEventListener('mousedown', (e) => {
          e.preventDefault();
          selectSuggestion(matches[idx]);
        });
        btn.addEventListener('click', () => {
          selectSuggestion(matches[idx]);
        });
      });

      hideAllSuggestLists();
      listEl.classList.remove('hidden');
    };

    inputEl.addEventListener('input', renderList);
    inputEl.addEventListener('focus', () => {
      if (inputEl.value.trim().length >= 2) renderList();
    });
  }

  attachAutocomplete(els.partInput, els.partSuggestList);
  attachAutocomplete(els.specInput, els.specSuggestList);
  attachAutocomplete(els.descInput, els.descSuggestList);

  document.addEventListener('click', (e) => {
    if (!e.target.closest('.autocomplete-wrap')) {
      hideAllSuggestLists();
    }
  });

  els.partInput.addEventListener('input', () => {
    const part = els.partInput.value.trim();
    if (part) {
      applyPartAutoFill(part);
    } else {
      els.descAutoBadge.classList.add('hidden');
      els.specAutoBadge.classList.add('hidden');
    }
  });

  els.ngForm.addEventListener('submit', async (e) => {
    e.preventDefault();
    const problemEl = els.ngForm.querySelector('input[name="problem"]:checked');

    const probVal = problemEl ? problemEl.value : '';
    const payload = {
      type: state.mode,
      status: deriveStatus(state.mode, probVal),
      date: els.dateInput.value,
      part: els.partInput.value.trim(),
      specification: els.specInput.value.trim(),
      description: els.descInput.value.trim(),
      qty: Number(els.qtyInput.value),
      lotNumber: els.lotInput.value.trim(),
      location: els.locationInput.value.trim(),
      problem: probVal,
      remark: els.remarkInput.value.trim(),
      recordedBy: els.recordedBySelect.value.trim(),
      photos: state.photos.slice()
    };

    if (!payload.date) {
      showToast('กรุณาเลือกวันที่ (Date)', 'error');
      els.dateInput.focus();
      return;
    }
    if (!payload.part) {
      showToast('กรุณากรอกรหัส Part', 'error');
      els.partInput.focus();
      return;
    }
    if (!payload.qty || payload.qty <= 0) {
      showToast('กรุณาระบุจำนวน QTY ที่เป็นตัวเลขมากกว่า 0', 'error');
      els.qtyInput.focus();
      return;
    }
    if (!payload.lotNumber) {
      showToast('กรุณากรอก Lot Number', 'error');
      els.lotInput.focus();
      return;
    }
    if (!payload.problem) {
      showToast('กรุณาเลือกประเภทปัญหา (Rework หรือ Scrap)', 'error');
      return;
    }
    if (!payload.recordedBy) {
      showToast('กรุณาเลือกชื่อผู้บันทึก (Recorded By)', 'error');
      els.recordedBySelect.focus();
      return;
    }

    localStorage.setItem(STORAGE_KEYS.RECORDER_NAME, payload.recordedBy);

    if (state.mode === 'QA') {
      if (probVal !== 'Rework' && probVal !== 'Scrap') {
        showToast('กรุณาเลือกผล QA Confirm (Rework หรือ Scrap)', 'error');
        return;
      }
      if (!state.gasUrl) {
        showToast('กรุณาเชื่อมต่อ Google Sheet ก่อน QA Confirm', 'error');
        return;
      }
      els.submitBtn.disabled = true;
      els.submitBtn.textContent = 'กำลังอัปเดตผล QA...';
      try {
        const res = await fetch(state.gasUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({
            action: 'qaConfirm',
            date: payload.date,
            part: payload.part,
            lotNumber: payload.lotNumber,
            problem: probVal,
            remark: payload.remark,
            recordedBy: payload.recordedBy
          })
        });
        const data = await res.json();
        if (data.status === 'ok') {
          showToast(`QA Confirm เป็น ${probVal} สำเร็จ!`, 'success');
          await fetchFromGoogleSheet(true);
          els.resetFormBtn.click();
        } else {
          throw new Error(data.message || 'QA Confirm failed');
        }
      } catch (err) {
        showToast('อัปเดตผล QA ไม่สำเร็จ: ' + err.message, 'error');
      } finally {
        els.submitBtn.disabled = false;
        setMode('QA');
      }
      return;
    }

    const ok = await submitToGoogleSheet(payload);
    if (ok) {
      // Keep Date if user wants to enter multiple items for the same date, clear scan & item fields
      els.scanInput.value = '';
      els.partInput.value = '';
      els.specInput.value = '';
      els.specAutoBadge.classList.add('hidden');
      els.descInput.value = '';
      els.descAutoBadge.classList.add('hidden');
      els.qtyInput.value = '';
      els.labelQtyHint.classList.add('hidden');
      els.lotInput.value = '';
      els.locationInput.value = '';
      els.remarkInput.value = '';
      state.photos = [];
      renderPhotoPreviews();
      els.scanFeedback.textContent = '';
      els.ngForm.querySelectorAll('input[name="problem"]').forEach(r => { r.checked = false; });
      els.scanInput.focus();
    }
  });

  els.resetFormBtn.addEventListener('click', () => {
    els.ngForm.reset();
    els.scanInput.value = '';
    els.specAutoBadge.classList.add('hidden');
    els.descAutoBadge.classList.add('hidden');
    els.labelQtyHint.classList.add('hidden');
    state.photos = [];
    renderPhotoPreviews();
    els.scanFeedback.textContent = '';
    els.scanInput.focus();
  });

  // Mode Switcher & Filters
  els.modeInBtn.addEventListener('click', () => setMode('IN'));
  els.modeQaBtn.addEventListener('click', () => setMode('QA'));
  els.modeOutBtn.addEventListener('click', () => setMode('OUT'));
  els.lotInput.addEventListener('input', () => {
    if (state.mode === 'OUT' || state.mode === 'QA') lookupExistingInRecord();
  });

  [els.filterDateFrom, els.filterDateTo, els.filterStatus, els.filterType, els.filterProblem, els.filterSearch].forEach(el => {
    if (!el) return;
    el.addEventListener('input', renderTable);
    el.addEventListener('change', renderTable);
  });

  els.clearFiltersBtn.addEventListener('click', () => {
    els.filterDateFrom.value = '';
    els.filterDateTo.value = '';
    if (els.filterStatus) els.filterStatus.value = 'ALL';
    if (els.filterType) els.filterType.value = 'ALL';
    els.filterProblem.value = 'ALL';
    els.filterSearch.value = '';
    renderTable();
  });

  els.refreshBtn.addEventListener('click', () => fetchFromGoogleSheet(false));
  els.exportExcelBtn.addEventListener('click', exportToExcel);
  if (els.exportAllStatusBtn) {
    els.exportAllStatusBtn.addEventListener('click', exportAllStatusesExcel);
  }

  // ============================================================
  // Kingdee Excel / CSV Part Master Import
  // ============================================================
  function findColumnKey(keys, candidates) {
    const lowerMap = keys.map(k => ({ orig: k, low: String(k).toLowerCase().trim() }));
    for (const cand of candidates) {
      const exact = lowerMap.find(k => k.low === cand);
      if (exact) return exact.orig;
    }
    for (const cand of candidates) {
      const partial = lowerMap.find(k => k.low.includes(cand));
      if (partial) return partial.orig;
    }
    return null;
  }

  async function handleKingdeeImport(file) {
    if (!file) return;
    if (typeof XLSX === 'undefined') {
      showToast('กำลังโหลดไลบรารีอ่าน Excel กรุณาลองใหม่อีกครั้ง', 'error');
      return;
    }

    els.importKingdeeBtn.disabled = true;
    els.importKingdeeBtn.textContent = 'กำลังอ่านไฟล์...';
    els.kingdeeStatus.textContent = '';

    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const firstSheet = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(firstSheet, { defval: '' });

      if (!rows.length) {
        throw new Error('ไม่พบข้อมูลในไฟล์');
      }

      const keys = Object.keys(rows[0]);
      const partKey = findColumnKey(keys, [
        'material code', 'material no', 'fnumber', 'part', 'item code', 'number', 'code', 'รหัสสินค้า', '物料编码', '物料代码'
      ]) || keys[0];
      const descKey = findColumnKey(keys, [
        'material name', 'fname', 'description', 'item name', 'name', 'รายละเอียด', 'ชื่อสินค้า', '物料名称'
      ]) || keys[1];
      const specKey = findColumnKey(keys, [
        'specification', 'spec', 'fmodel', 'model', '规格型号'
      ]);

      if (!partKey || !descKey) {
        throw new Error('ไม่พบคอลัมน์รหัสสินค้าและชื่อสินค้า');
      }

      const items = [];
      rows.forEach(r => {
        const part = String(r[partKey] || '').trim();
        const desc = String(r[descKey] || '').trim();
        const spec = specKey ? String(r[specKey] || '').trim() : '';
        if (part && desc) {
          state.partMaster[part] = desc;
          items.push({ part, description: desc, specification: spec });
        }
      });

      if (!items.length) {
        throw new Error('ไม่พบแถวที่มีรหัส Part และ Description');
      }

      saveJson(STORAGE_KEYS.PART_MASTER, state.partMaster);
      updateConnectionUI();

      let sheetMsg = 'บันทึกในเครื่องเรียบร้อยแล้ว';
      if (state.gasUrl) {
        els.importKingdeeBtn.textContent = 'กำลังอัปโหลดขึ้น Sheet...';
        try {
          const res = await fetch(state.gasUrl, {
            method: 'POST',
            headers: { 'Content-Type': 'text/plain;charset=utf-8' },
            body: JSON.stringify({ action: 'importPartMaster', items })
          });
          const data = await res.json();
          if (data.status === 'ok') {
            sheetMsg = `ซิงค์ขึ้น Google Sheet แล้ว (เพิ่มใหม่ ${data.added || 0} รายการ)`;
          }
        } catch {
          sheetMsg = 'บันทึกในเครื่องแล้ว (หากต้องการซิงค์ขึ้น Sheet ให้อัปเดต Code.gs เวอร์ชั่นล่าสุด)';
        }
      }

      els.kingdeeStatus.textContent = `อ่านไฟล์สำเร็จ ${items.length.toLocaleString()} รายการ (${partKey} → ${descKey}) • ${sheetMsg}`;
      showToast(`นำเข้า Part Master จาก Kingdee สำเร็จ ${items.length.toLocaleString()} รายการ`, 'success');
    } catch (err) {
      console.error('Kingdee import error:', err);
      els.kingdeeStatus.textContent = 'เกิดข้อผิดพลาด: ' + err.message;
      showToast('นำเข้าไฟล์ไม่สำเร็จ: ' + err.message, 'error');
    } finally {
      els.kingdeeFileInput.value = '';
      els.importKingdeeBtn.disabled = false;
      els.importKingdeeBtn.textContent = '📂 เลือกไฟล์ Kingdee (.xlsx / .csv)';
    }
  }

  // Settings Modal
  els.openSettingsBtn.addEventListener('click', () => {
    els.gasUrlInput.value = state.gasUrl;
    updateConnectionUI();
    els.settingsModal.classList.remove('hidden');
  });

  els.importKingdeeBtn.addEventListener('click', () => els.kingdeeFileInput.click());
  els.kingdeeFileInput.addEventListener('change', (e) => {
    const file = e.target.files && e.target.files[0];
    if (file) handleKingdeeImport(file);
  });

  document.querySelectorAll('[data-close-modal]').forEach(el => {
    el.addEventListener('click', () => els.settingsModal.classList.add('hidden'));
  });

  els.saveSettingsBtn.addEventListener('click', () => {
    const url = els.gasUrlInput.value.trim();
    state.gasUrl = url;
    localStorage.setItem(STORAGE_KEYS.GAS_URL, url);
    updateConnectionUI();
    els.settingsModal.classList.add('hidden');
    if (url) {
      fetchFromGoogleSheet();
    } else {
      showToast('เปลี่ยนเป็น Local Mode แล้ว');
    }
  });

  els.copyGasBtn.addEventListener('click', async () => {
    try {
      const res = await fetch('Code.gs');
      const code = await res.text();
      await navigator.clipboard.writeText(code);
      showToast('คัดลอกโค้ด Code.gs แล้ว!', 'success');
    } catch {
      showToast('กรุณาเปิดไฟล์ Code.gs ในโปรเจกต์เพื่อคัดลอก', 'error');
    }
  });

  // Mobile Bottom Tab Switcher (tapping Scan tab while active opens camera directly)
  els.mobileNavBtns.forEach(btn => {
    btn.addEventListener('click', () => {
      const targetId = btn.dataset.tab;
      const wasActive = btn.classList.contains('active');
      els.mobileNavBtns.forEach(b => b.classList.toggle('active', b === btn));
      els.panelViews.forEach(panel => {
        panel.classList.toggle('active-panel', panel.id === targetId);
      });
      if (targetId === 'panelScan' && wasActive) {
        toggleCamera();
      } else {
        window.scrollTo({ top: 0, behavior: 'smooth' });
      }
    });
  });

  // Add new recorder name to Dropdown & Google Sheet
  async function handleSaveNewRecorder() {
    const newName = els.newRecorderInput.value.trim();
    if (!newName) {
      showToast('กรุณาพิมพ์ชื่อผู้บันทึก', 'error');
      els.newRecorderInput.focus();
      return;
    }

    state.recorders = mergeRecorders(state.recorders, [newName]);
    saveJson(STORAGE_KEYS.RECORDERS, state.recorders);
    localStorage.setItem(STORAGE_KEYS.RECORDER_NAME, newName);
    renderRecordersDropdown(newName);
    els.newRecorderInput.value = '';
    els.addRecorderRow.classList.add('hidden');

    if (!state.gasUrl) {
      showToast(`เพิ่มชื่อ "${newName}" ในเครื่องแล้ว`, 'success');
      return;
    }

    els.saveRecorderBtn.disabled = true;
    try {
      const res = await fetch(state.gasUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ action: 'addRecorder', name: newName })
      });
      const data = await res.json();
      if (data.status === 'ok') {
        if (Array.isArray(data.recorders)) {
          state.recorders = mergeRecorders(data.recorders, state.recorders);
          saveJson(STORAGE_KEYS.RECORDERS, state.recorders);
          renderRecordersDropdown(newName);
        }
        showToast(`เพิ่มชื่อ "${newName}" ลง Google Sheet เรียบร้อย!`, 'success');
      }
    } catch (err) {
      console.error('Add recorder error:', err);
      showToast(`เพิ่มชื่อ "${newName}" ใน Dropdown แล้ว (ซิงค์ Sheet ไม่สำเร็จ)`, 'error');
    } finally {
      els.saveRecorderBtn.disabled = false;
    }
  }

  els.toggleAddRecorderBtn.addEventListener('click', () => {
    els.addRecorderRow.classList.toggle('hidden');
    if (!els.addRecorderRow.classList.contains('hidden')) {
      els.newRecorderInput.focus();
    }
  });
  els.cancelRecorderBtn.addEventListener('click', () => {
    els.newRecorderInput.value = '';
    els.addRecorderRow.classList.add('hidden');
  });
  els.saveRecorderBtn.addEventListener('click', handleSaveNewRecorder);
  els.newRecorderInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      handleSaveNewRecorder();
    }
  });
  els.recordedBySelect.addEventListener('change', () => {
    localStorage.setItem(STORAGE_KEYS.RECORDER_NAME, els.recordedBySelect.value);
  });

  // Photo Evidence Camera listeners
  els.openPhotoCamBtn.addEventListener('click', openPhotoCamera);
  els.closePhotoCamBtn.addEventListener('click', closePhotoCamera);
  els.donePhotoCamBtn.addEventListener('click', closePhotoCamera);
  els.snapPhotoBtn.addEventListener('click', snapPhotoFromVideo);
  els.nativeMultiPhotoBtn.addEventListener('click', () => els.nativeMultiPhotoInput.click());
  els.nativeMultiPhotoInput.addEventListener('change', (e) => handleNativeMultiPhotos(e.target.files));

  document.querySelectorAll('[data-close-gallery]').forEach(el => {
    el.addEventListener('click', () => els.photoGalleryModal.classList.add('hidden'));
  });

  if (els.scanHistoryStatusFilter) {
    els.scanHistoryStatusFilter.addEventListener('change', renderScanHistory);
  }

  // Initialize
  setMode('IN');
  renderRecordersDropdown(localStorage.getItem(STORAGE_KEYS.RECORDER_NAME) || 'นิตยา');
  updateConnectionUI();
  loadStaticPartMaster();
  if (state.gasUrl) {
    // Fast initial load using part-master.json; skipMaster=1 loads reports in <1s
    fetchFromGoogleSheet(true);
  } else {
    renderTable();
  }

  async function loadStaticPartMaster() {
    try {
      const res = await fetch('part-master.json?v=22');
      if (!res.ok) return;
      const staticMap = await res.json();
      if (staticMap && typeof staticMap === 'object') {
        state.partMaster = mergeClientPartMaster(state.partMaster, staticMap);
        saveJson(STORAGE_KEYS.PART_MASTER, state.partMaster);
        updateConnectionUI();
        const currentPart = els.partInput.value.trim();
        if (currentPart && (!els.descInput.value.trim() || !els.specInput.value.trim())) {
          applyPartAutoFill(currentPart);
        }
      }
    } catch {
      // ignore if offline
    }
  }
})();
