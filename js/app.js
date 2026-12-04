(function () {
  const Data = window.ConcreteLabData;
  const AI = window.ConcreteLabAI;
  const Excel = window.ConcreteLabExcel;
  const ImgExport = window.ConcreteLabImage;
  const Builder = window.ExcelReportBuilder;

  let state = Data.loadState();
  let currentUpload = null; // { base64, mimeType, dataUrl, isSampleDemo }
  let currentSpecimens = [{ loadKn: '', mpa: '' }];
  let editingEntryId = null;

  const $ = (id) => document.getElementById(id);

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function saveAll() {
    Data.saveJson(Data.STORAGE_KEYS.ENTRIES, state.entries);
    Data.saveJson(Data.STORAGE_KEYS.META, state.meta);
    Data.saveJson(Data.STORAGE_KEYS.MIX_RATIOS, state.mixRatios);
    Data.saveJson(Data.STORAGE_KEYS.SETTINGS, state.settings);
    Data.saveJson(Data.STORAGE_KEYS.TELEGRAM_BATCHES, state.telegramBatches);
    updateHeaderPills();
  }

  function updateHeaderPills() {
    $('pillBranch').textContent = `សាខា: ${state.meta.branch || 'បាត់ដំបង'} (${state.meta.branchCode || 'WH2'})`;
    $('pillCount').textContent = `${state.entries.length} ករណីតេស្ត`;
    const apiPill = $('pillApiStatus');
    if (state.settings.apiKey && state.settings.apiKey.trim()) {
      apiPill.textContent = `ភ្ជាប់ API (${state.settings.provider.toUpperCase()})`;
      apiPill.className = 'pill ok';
    } else if (state.settings.backendUrl) {
      apiPill.textContent = 'ភ្ជាប់ Backend API';
      apiPill.className = 'pill ok';
    } else {
      apiPill.textContent = 'Demo Mode / មិនទាន់ដាក់ API Key';
      apiPill.className = 'pill warn';
    }
  }

  // ==================== TABS ====================
  function switchTab(tabName) {
    document.querySelectorAll('.tab-btn').forEach(btn => {
      btn.classList.toggle('active', btn.dataset.tab === tabName);
    });
    document.querySelectorAll('.tab-panel').forEach(panel => {
      panel.classList.toggle('active', panel.id === `tab-${tabName}`);
    });
    if (tabName === 'daily') renderDailyReport();
    if (tabName === 'management') renderManagementView();
  }

  document.querySelectorAll('.tab-btn').forEach(btn => {
    btn.addEventListener('click', () => switchTab(btn.dataset.tab));
  });

  // ==================== TAB 1: WHITEBOARD UPLOAD & 3-AI PIPELINE ====================
  function setAgentStep(num, statusClass, statusLabel, logText) {
    const step = $(`agentStep${num}`);
    step.className = `agent-step ${statusClass || ''}`;
    $(`agentStatus${num}`).textContent = statusLabel;
    if (logText) $(`agentLog${num}`).textContent = logText;
  }

  function renderSpecimensTable() {
    const tbody = $('specimensTbody');
    tbody.innerHTML = '';
    currentSpecimens.forEach((spec, idx) => {
      const tr = document.createElement('tr');
      tr.innerHTML = `
        <td><strong>${idx + 1}</strong></td>
        <td><input type="number" step="0.01" class="spec-kn" data-idx="${idx}" value="${escapeHtml(spec.loadKn)}" style="width:110px; padding:5px;" /></td>
        <td><input type="number" step="0.01" class="spec-mpa" data-idx="${idx}" value="${escapeHtml(spec.mpa)}" style="width:110px; padding:5px;" /></td>
        <td><button type="button" class="btn btn-sm btn-danger spec-del" data-idx="${idx}">×</button></td>
      `;
      tbody.appendChild(tr);
    });

    tbody.querySelectorAll('.spec-kn').forEach(inp => {
      inp.addEventListener('input', (e) => {
        currentSpecimens[Number(e.target.dataset.idx)].loadKn = e.target.value;
      });
    });
    tbody.querySelectorAll('.spec-mpa').forEach(inp => {
      inp.addEventListener('input', (e) => {
        currentSpecimens[Number(e.target.dataset.idx)].mpa = e.target.value;
      });
    });
    tbody.querySelectorAll('.spec-del').forEach(btn => {
      btn.addEventListener('click', (e) => {
        if (currentSpecimens.length <= 1) return;
        currentSpecimens.splice(Number(e.target.dataset.idx), 1);
        renderSpecimensTable();
      });
    });
  }

  function populateEntryForm(rec) {
    $('fNo').value = rec.no ?? (state.entries.length + 1);
    $('fReportDate').value = rec.reportDate || state.meta.isoDate || new Date().toISOString().slice(0, 10);
    $('fCastingDate').value = rec.castingDate || '';
    $('fCustomer').value = rec.customer || '';
    $('fLabCode').value = rec.labCode || '';
    $('fSalesperson').value = rec.salesperson || '';
    $('fLocation').value = rec.location || '';
    $('fProjectType').value = rec.projectType || '';
    $('fWorkType').value = rec.workType || '';
    $('fSlump').value = rec.slump || '';
    $('fStrengthGrade').value = rec.strengthGrade || '';
    $('fAge').value = rec.age ?? 7;
    $('fAvgMpa').value = rec.avgMpa ?? '';
    $('fPercent').value = rec.percent ?? '';
    $('fCementType').value = rec.cementType || '';
    $('fMixCement').value = rec.mixCement ?? '';
    $('fMixStone').value = rec.mixStone ?? '';
    $('fMixSand').value = rec.mixSand ?? '';
    $('fMixWater').value = rec.mixWater ?? '';
    $('fMixAdmixtureQty').value = rec.mixAdmixtureQty ?? '';
    $('fMixAdmixtureName').value = rec.mixAdmixtureName || '';
    $('fOther').value = rec.other || 'កន្លែង';
    currentSpecimens = (Array.isArray(rec.specimens) && rec.specimens.length > 0)
      ? rec.specimens.map(s => ({ loadKn: s.loadKn ?? '', mpa: s.mpa ?? '' }))
      : [{ loadKn: '', mpa: '' }];
    renderSpecimensTable();
  }

  function readEntryForm() {
    const reportIso = $('fReportDate').value || state.meta.isoDate || new Date().toISOString().slice(0, 10);
    return {
      id: editingEntryId || `entry-${Date.now()}`,
      reportDate: reportIso,
      no: $('fNo').value.trim() || String(state.entries.length + 1),
      castingDate: $('fCastingDate').value.trim(),
      customer: $('fCustomer').value.trim(),
      labCode: $('fLabCode').value.trim(),
      salesperson: $('fSalesperson').value.trim(),
      location: $('fLocation').value.trim(),
      projectType: $('fProjectType').value.trim(),
      workType: $('fWorkType').value.trim(),
      slump: $('fSlump').value.trim(),
      strengthGrade: $('fStrengthGrade').value.trim(),
      age: Number($('fAge').value) || 7,
      specimens: currentSpecimens.map(s => ({
        loadKn: s.loadKn !== '' ? Number(s.loadKn) : '',
        mpa: s.mpa !== '' ? Number(s.mpa) : ''
      })),
      avgMpa: $('fAvgMpa').value !== '' ? Number($('fAvgMpa').value) : '',
      percent: $('fPercent').value !== '' ? Number($('fPercent').value) : '',
      cementType: $('fCementType').value.trim(),
      mixCement: $('fMixCement').value !== '' ? Number($('fMixCement').value) : '',
      mixStone: $('fMixStone').value !== '' ? Number($('fMixStone').value) : '',
      mixSand: $('fMixSand').value !== '' ? Number($('fMixSand').value) : '',
      mixWater: $('fMixWater').value !== '' ? Number($('fMixWater').value) : '',
      mixAdmixtureQty: $('fMixAdmixtureQty').value !== '' ? Number($('fMixAdmixtureQty').value) : '',
      mixAdmixtureName: $('fMixAdmixtureName').value.trim(),
      other: $('fOther').value.trim()
    };
  }

  async function handleFileSelected(file) {
    if (!file) return;
    const data = await AI.fileToBase64(file);
    currentUpload = { ...data, isSampleDemo: false };
    $('whiteboardPreviewImg').src = data.dataUrl;
    $('whiteboardPreviewBox').style.display = 'block';
    $('scanWarnings').innerHTML = '';
    setAgentStep(1, '', 'រង់ចាំ', 'បានផ្ទុករូបភាពរួចរាល់ — ចុចប៊ូតុង "ដំណើរការ AI ទាំង ៣ ជំហាន"');
    setAgentStep(2, '', 'រង់ចាំ', 'រង់ចាំ AI Agent 1...');
    setAgentStep(3, '', 'រង់ចាំ', 'រង់ចាំ AI Agent 2...');
  }

  const dropZone = $('whiteboardDropZone');
  dropZone.addEventListener('click', () => $('whiteboardFileInput').click());
  dropZone.addEventListener('dragover', (e) => { e.preventDefault(); dropZone.classList.add('dragover'); });
  dropZone.addEventListener('dragleave', () => dropZone.classList.remove('dragover'));
  dropZone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropZone.classList.remove('dragover');
    if (e.dataTransfer.files?.[0]) handleFileSelected(e.dataTransfer.files[0]);
  });
  $('whiteboardFileInput').addEventListener('change', (e) => {
    if (e.target.files?.[0]) handleFileSelected(e.target.files[0]);
  });

  $('btnLoadSampleWhiteboard').addEventListener('click', async () => {
    try {
      const resp = await fetch('assets/sample-whiteboard.jpg');
      const blob = await resp.blob();
      const data = await AI.fileToBase64(blob);
      currentUpload = { ...data, isSampleDemo: true };
      $('whiteboardPreviewImg').src = data.dataUrl;
      $('whiteboardPreviewBox').style.display = 'block';
      $('btnRunAiPipeline').click();
    } catch (err) {
      alert('មិនអាចផ្ទុករូបភាពគំរូបានទេ: ' + err.message);
    }
  });

  $('btnRunAiPipeline').addEventListener('click', async () => {
    if (!currentUpload) {
      alert('សូមជ្រើសរើសរូបភាពក្តារខៀនជាមុនសិន ឬចុច "សាកល្បងរូបក្តារខៀនគំរូ"!');
      return;
    }
    const btn = $('btnRunAiPipeline');
    btn.disabled = true;
    $('scanWarnings').innerHTML = '';

    try {
      setAgentStep(1, 'running', 'កំពុងដំណើរការ...', 'កំពុងបញ្ជូនរូបភាពទៅ AI Vision OCR...');
      const { mode, extracted } = await AI.runAgent1VisionOCR({
        base64: currentUpload.base64,
        mimeType: currentUpload.mimeType,
        isSampleDemo: currentUpload.isSampleDemo,
        settings: state.settings,
        onLog: (msg) => setAgentStep(1, 'running', 'កំពុងដំណើរការ...', msg)
      });
      setAgentStep(1, 'done', 'ជោគជ័យ', `ចាប់យកបានករណី: ${extracted.customer || 'N/A'} (${extracted.specimens?.length || 0} ដុំតេស្ត) [${mode}]`);

      setAgentStep(2, 'running', 'កំពុងផ្គូផ្គង...', 'កំពុងផ្គូផ្គងសមាមាត្រ 1m³...');
      const { mergedRecord, warnings, matchedFrom } = AI.runAgent2MixAndQA(
        extracted,
        state.mixRatios,
        state.telegramBatches,
        (msg) => setAgentStep(2, 'running', 'កំពុងផ្គូផ្គង...', msg)
      );
      setAgentStep(2, 'done', 'ជោគជ័យ', `ផ្គូផ្គងពី: ${matchedFrom} • ${mergedRecord.strengthGrade} (${mergedRecord.cementType})`);

      setAgentStep(3, 'running', 'កំពុងរៀបចំ...', 'កំពុងរៀបចំ Auto-Merge Excel...');
      const layoutPlan = AI.runAgent3LayoutPlan(
        mergedRecord,
        (msg) => setAgentStep(3, 'running', 'កំពុងរៀបចំ...', msg)
      );
      setAgentStep(3, 'done', 'រួចរាល់', `ត្រៀម Auto-Merge ${layoutPlan.specimenCount} ជួរដេក (${layoutPlan.autoMergedColumns} ជួរឈរ)`);

      // Infer reportDate from testDate if available
      const testIso = Data.toIsoDate(mergedRecord.testDate);
      if (testIso) mergedRecord.reportDate = testIso;

      editingEntryId = null;
      populateEntryForm(mergedRecord);

      if (warnings.length) {
        $('scanWarnings').innerHTML = warnings.map(w => `<div class="alert alert-warn">⚠️ ${escapeHtml(w)}</div>`).join('');
      } else {
        $('scanWarnings').innerHTML = `<div class="alert alert-ok">✅ AI ទាំង ៣ ជំហានបានស្រង់ និងផ្គូផ្គងទិន្នន័យរួចរាល់! សូមពិនិត្យខាងស្តាំ រួចចុច "បញ្ចូលទៅក្នុងតារាងរបាយការណ៍ Excel"។</div>`;
      }
    } catch (err) {
      setAgentStep(1, 'error', 'បរាជ័យ', err.message);
      $('scanWarnings').innerHTML = `<div class="alert alert-warn">❌ ${escapeHtml(err.message)}</div>`;
    } finally {
      btn.disabled = false;
    }
  });

  $('btnAddSpecimen').addEventListener('click', () => {
    currentSpecimens.push({ loadKn: '', mpa: '' });
    renderSpecimensTable();
  });

  $('btnRecalcAvg').addEventListener('click', () => {
    const valid = currentSpecimens.map(s => Number(s.mpa)).filter(n => Number.isFinite(n) && n > 0);
    if (!valid.length) return;
    const avg = +(valid.reduce((a, b) => a + b, 0) / valid.length).toFixed(2);
    $('fAvgMpa').value = avg;
    const targetM = String($('fStrengthGrade').value || '').match(/(\d+(?:\.\d+)?)/);
    if (targetM) {
      $('fPercent').value = Math.round((avg / Number(targetM[1])) * 100);
    }
  });

  $('btnApplyMixPreset').addEventListener('click', () => {
    const grade = $('fStrengthGrade').value.trim().toUpperCase();
    const match = state.mixRatios.find(m => m.strengthGrade.toUpperCase() === grade);
    if (!match) {
      alert(`រកមិនឃើញសមាមាត្រសម្រាប់ "${grade}" នៅក្នុងបណ្ណាល័យទេ។`);
      return;
    }
    $('fCementType').value = match.cementType;
    $('fMixCement').value = match.mixCement;
    $('fMixStone').value = match.mixStone;
    $('fMixSand').value = match.mixSand;
    $('fMixWater').value = match.mixWater;
    $('fMixAdmixtureQty').value = match.mixAdmixtureQty;
    $('fMixAdmixtureName').value = match.mixAdmixtureName;
  });

  $('btnResetEntryForm').addEventListener('click', () => {
    editingEntryId = null;
    populateEntryForm({ reportDate: state.meta.isoDate, age: 7, other: 'កន្លែង' });
  });

  $('btnSaveToReport').addEventListener('click', () => {
    const rec = readEntryForm();
    if (!rec.customer && !rec.location && !rec.specimens.some(s => s.loadKn || s.mpa)) {
      alert('សូមបំពេញទិន្នន័យយ៉ាងតិចឈ្មោះអតិថិជន ឬដុំតេស្ត!');
      return;
    }
    if (editingEntryId) {
      const idx = state.entries.findIndex(e => e.id === editingEntryId);
      if (idx >= 0) state.entries[idx] = rec;
      else state.entries.push(rec);
      editingEntryId = null;
    } else {
      state.entries.push(rec);
    }
    if (rec.reportDate) {
      state.meta.isoDate = rec.reportDate;
      state.meta.reportDate = Data.formatShortReportDate(rec.reportDate);
    }
    saveAll();
    switchTab('daily');
  });

  // ==================== TAB 2: DAILY EXCEL REPORT ====================
  function populateDailyDateFilter() {
    const sel = $('filterDailyDate');
    const prev = sel.value || 'all';
    const dates = [...new Set(state.entries.map(e => e.reportDate).filter(Boolean))].sort().reverse();
    sel.innerHTML = `<option value="all">បង្ហាញទាំងអស់ (${state.entries.length})</option>` +
      dates.map(d => `<option value="${d}">${Data.formatShortReportDate(d)} (${d})</option>`).join('');
    if ([...sel.options].some(o => o.value === prev)) sel.value = prev;
  }

  function getFilteredDailyEntries() {
    const d = $('filterDailyDate').value;
    if (!d || d === 'all') return state.entries;
    return state.entries.filter(e => e.reportDate === d);
  }

  function syncMetaInputsToPaper() {
    $('mReportDate').value = state.meta.reportDate || '';
    $('mBranch').value = state.meta.branch || '';
    $('mBranchCode').value = state.meta.branchCode || '';
    $('mRefCode').value = state.meta.refCode || '';

    $('paperTitle').textContent = `របាយការណ៍នៃការធ្វើតេស្តសំណាកបេតុងថ្ងៃទី :${state.meta.reportDate || ''}`;
    $('paperBranch').textContent = `សាខា: ${state.meta.branch || ''}`;
    $('paperCode').textContent = `លេខកូដ: ${state.meta.branchCode || ''}`;
    $('paperRef').textContent = `លេខកូដឯកសារយោង៖ ${state.meta.refCode || ''}`;
  }

  ['mReportDate', 'mBranch', 'mBranchCode', 'mRefCode'].forEach(id => {
    $(id).addEventListener('input', () => {
      state.meta.reportDate = $('mReportDate').value;
      state.meta.branch = $('mBranch').value;
      state.meta.branchCode = $('mBranchCode').value;
      state.meta.refCode = $('mRefCode').value;
      saveAll();
      syncMetaInputsToPaper();
    });
  });

  $('filterDailyDate').addEventListener('change', () => {
    const val = $('filterDailyDate').value;
    if (val !== 'all') {
      state.meta.reportDate = Data.formatShortReportDate(val);
      saveAll();
    }
    renderDailyReport();
  });

  function renderDailyReport() {
    populateDailyDateFilter();
    syncMetaInputsToPaper();
    const list = getFilteredDailyEntries();
    const tbody = $('dailyReportTbody');

    let html = `<tr class="section-row"><td colspan="23">I. អតិថិជន</td></tr>`;

    list.forEach((entry, idx) => {
      const specs = (Array.isArray(entry.specimens) && entry.specimens.length > 0)
        ? entry.specimens
        : [{ loadKn: '', mpa: '' }];
      const span = specs.length;
      const rs = span > 1 ? ` rowspan="${span}"` : '';

      const firstSpec = specs[0] || {};
      const fmtNum = (v) => (v !== '' && v !== null && v !== undefined && Number.isFinite(Number(v)))
        ? Number(v).toFixed(2)
        : escapeHtml(v);

      html += `<tr>
        <td${rs}>
          <div>${escapeHtml(entry.no || (idx + 1))}</div>
          <div class="row-actions no-export">
            <button type="button" class="btn btn-sm" data-edit="${entry.id}" title="កែ" style="padding:1px 4px;font-size:10px;">✎</button>
            <button type="button" class="btn btn-sm btn-danger" data-del="${entry.id}" title="លុប" style="padding:1px 4px;font-size:10px;">×</button>
          </div>
        </td>
        <td${rs}>${escapeHtml(entry.castingDate)}</td>
        <td${rs}>${escapeHtml(entry.customer)}</td>
        <td${rs}>${escapeHtml(entry.labCode)}</td>
        <td${rs}>${escapeHtml(entry.salesperson)}</td>
        <td${rs}>${escapeHtml(entry.location)}</td>
        <td${rs}>${escapeHtml(entry.projectType)}</td>
        <td${rs}>${escapeHtml(entry.workType)}</td>
        <td${rs}>${escapeHtml(entry.slump)}</td>
        <td${rs}>${escapeHtml(entry.strengthGrade)}</td>
        <td${rs}>${escapeHtml(entry.age)}</td>
        <td>${fmtNum(firstSpec.loadKn)}</td>
        <td>${fmtNum(firstSpec.mpa)}</td>
        <td${rs}>${fmtNum(entry.avgMpa)}</td>
        <td${rs}>${escapeHtml(entry.percent)}</td>
        <td${rs}>${escapeHtml(entry.cementType)}</td>
        <td${rs}>${escapeHtml(entry.mixCement)}</td>
        <td${rs}>${escapeHtml(entry.mixStone)}</td>
        <td${rs}>${escapeHtml(entry.mixSand)}</td>
        <td${rs}>${escapeHtml(entry.mixWater)}</td>
        <td${rs}>${escapeHtml(entry.mixAdmixtureQty)}</td>
        <td${rs}>${escapeHtml(entry.mixAdmixtureName)}</td>
        <td${rs}>${escapeHtml(entry.other)}</td>
      </tr>`;

      for (let i = 1; i < span; i++) {
        const s = specs[i] || {};
        html += `<tr>
          <td>${fmtNum(s.loadKn)}</td>
          <td>${fmtNum(s.mpa)}</td>
        </tr>`;
      }
    });

    tbody.innerHTML = html;

    tbody.querySelectorAll('[data-edit]').forEach(btn => {
      btn.addEventListener('click', () => {
        const found = state.entries.find(e => e.id === btn.dataset.edit);
        if (!found) return;
        editingEntryId = found.id;
        populateEntryForm(found);
        switchTab('scan');
      });
    });

    tbody.querySelectorAll('[data-del]').forEach(btn => {
      btn.addEventListener('click', () => {
        if (!confirm('តើអ្នកពិតជាចង់លុបជួរនេះចេញពីរបាយការណ៍មែនទេ?')) return;
        state.entries = state.entries.filter(e => e.id !== btn.dataset.del);
        saveAll();
        renderDailyReport();
      });
    });
  }

  $('btnExportDailyXlsx').addEventListener('click', async () => {
    try {
      await Excel.exportDailyExcel(state.meta, getFilteredDailyEntries());
    } catch (err) {
      alert('បរាជ័យក្នុងការបង្កើត Excel: ' + err.message);
    }
  });

  $('btnExportDailyPng').addEventListener('click', async () => {
    try {
      const safeDate = String(state.meta.reportDate || 'report').replace(/[^\w-]+/g, '-');
      await ImgExport.exportReportAsImage('reportPaper', `Concrete-Report-${state.meta.branchCode}-${safeDate}.png`);
    } catch (err) {
      alert('បរាជ័យក្នុងការបង្កើតរូបភាព: ' + err.message);
    }
  });

  $('btnRestoreSeed').addEventListener('click', () => {
    if (!confirm('ស្តារទិន្នន័យគំរូ Battambang WH2 ឡើងវិញ?')) return;
    state.entries = JSON.parse(JSON.stringify(Data.SEED_ENTRIES));
    state.meta = JSON.parse(JSON.stringify(Data.DEFAULT_META));
    saveAll();
    renderDailyReport();
  });

  // ==================== TAB 3: WEEKLY & MONTHLY MANAGEMENT ====================
  function getPeriodKeyForEntry(entry, periodType) {
    const dt = Data.parseFlexibleDate(entry.reportDate || entry.testDate || entry.castingDate);
    if (!dt) return 'មិនបញ្ជាក់';
    if (periodType === 'monthly') {
      return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}`;
    }
    return Data.getIsoWeekKey(dt);
  }

  function populatePeriodOptions() {
    const pType = $('mgmtPeriodType').value;
    const wrap = $('mgmtPeriodSelectWrap');
    const sel = $('mgmtPeriodValue');
    if (pType === 'all') {
      wrap.style.display = 'none';
      return;
    }
    wrap.style.display = 'block';
    const keys = [...new Set(state.entries.map(e => getPeriodKeyForEntry(e, pType)))].sort().reverse();
    sel.innerHTML = keys.map(k => `<option value="${k}">${k}</option>`).join('');
  }

  function getManagementFilteredEntries() {
    const pType = $('mgmtPeriodType').value;
    if (pType === 'all') return state.entries;
    const pVal = $('mgmtPeriodValue').value;
    return state.entries.filter(e => getPeriodKeyForEntry(e, pType) === pVal);
  }

  function renderManagementView() {
    populatePeriodOptions();
    const list = getManagementFilteredEntries();
    const stats = Builder.computeManagementStats(list);
    const passRate = stats.totalTests ? Math.round(((stats.pass100 + stats.pass85) / stats.totalTests) * 100) : 0;

    $('mgmtKpiGrid').innerHTML = `
      <div class="kpi-card">
        <div class="kpi-label">ចំនួនករណីតេស្តសរុប</div>
        <div class="kpi-value">${stats.totalTests}</div>
        <div class="kpi-sub">ដុំសំណាកសរុប ${stats.totalSpecimens} ដុំ</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">មធ្យមភាគ % កម្លាំងបេតុង</div>
        <div class="kpi-value">${stats.avgPercent}%</div>
        <div class="kpi-sub">ធៀបនឹងថ្នាក់កម្លាំងគោលដៅ</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">ជាប់គោលដៅ >= 100%</div>
        <div class="kpi-value" style="color:#047857;">${stats.pass100}</div>
        <div class="kpi-sub">85%-99%: ${stats.pass85} • អត្រាជាប់ស្តង់ដារ ${passRate}%</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">ក្រោម 85% (ត្រូវតាមដាន)</div>
        <div class="kpi-value" style="color:${stats.below85 > 0 ? '#b91c1c' : '#047857'};">${stats.below85}</div>
        <div class="kpi-sub">សាខា ${escapeHtml(state.meta.branch)} (${escapeHtml(state.meta.branchCode)})</div>
      </div>
    `;

    $('mgmtGradeTbody').innerHTML = stats.byGrade.map(g => {
      const avgMpa = g.tests ? (g.sumMpa / g.tests).toFixed(2) : '0.00';
      const avgPct = g.pctCount ? (g.sumPct / g.pctCount).toFixed(1) : '0.0';
      return `<tr>
        <td><strong>${escapeHtml(g.grade)}</strong></td>
        <td>${g.tests}</td>
        <td>${g.specimens}</td>
        <td>${avgMpa}</td>
        <td><strong>${avgPct}%</strong></td>
      </tr>`;
    }).join('') || '<tr><td colspan="5">មិនទាន់មានទិន្នន័យ</td></tr>';

    $('mgmtSalesTbody').innerHTML = stats.bySalesperson.map(s => {
      const avgPct = s.pctCount ? (s.sumPct / s.pctCount).toFixed(1) : 0;
      const width = Math.min(100, Math.max(0, Number(avgPct)));
      return `<tr>
        <td><strong>${escapeHtml(s.name)}</strong></td>
        <td>${s.tests}</td>
        <td>${s.specimens}</td>
        <td>${avgPct}%</td>
        <td style="width:120px;"><div class="bar-track"><div class="bar-fill" style="width:${width}%"></div></div></td>
      </tr>`;
    }).join('') || '<tr><td colspan="5">មិនទាន់មានទិន្នន័យ</td></tr>';

    $('mgmtDailyTbody').innerHTML = stats.byDate.map(d => {
      const avgPct = d.pctCount ? (d.sumPct / d.pctCount).toFixed(1) : '0.0';
      return `<tr>
        <td>${escapeHtml(d.date)}</td>
        <td>${d.tests}</td>
        <td>${d.specimens}</td>
        <td><strong>${avgPct}%</strong></td>
      </tr>`;
    }).join('') || '<tr><td colspan="4">មិនទាន់មានទិន្នន័យ</td></tr>';
  }

  $('mgmtPeriodType').addEventListener('change', renderManagementView);
  $('mgmtPeriodValue').addEventListener('change', () => {
    const pType = $('mgmtPeriodType').value;
    const list = getManagementFilteredEntries();
    // Re-render without resetting select
    const stats = Builder.computeManagementStats(list);
    const passRate = stats.totalTests ? Math.round(((stats.pass100 + stats.pass85) / stats.totalTests) * 100) : 0;
    $('mgmtKpiGrid').children[0].querySelector('.kpi-value').textContent = stats.totalTests;
    $('mgmtKpiGrid').children[0].querySelector('.kpi-sub').textContent = `ដុំសំណាកសរុប ${stats.totalSpecimens} ដុំ`;
    $('mgmtKpiGrid').children[1].querySelector('.kpi-value').textContent = `${stats.avgPercent}%`;
    $('mgmtKpiGrid').children[2].querySelector('.kpi-value').textContent = stats.pass100;
    $('mgmtKpiGrid').children[2].querySelector('.kpi-sub').textContent = `85%-99%: ${stats.pass85} • អត្រាជាប់ស្តង់ដារ ${passRate}%`;
    $('mgmtKpiGrid').children[3].querySelector('.kpi-value').textContent = stats.below85;
    // Also update tables via helper
    $('mgmtGradeTbody').innerHTML = stats.byGrade.map(g => {
      const avgMpa = g.tests ? (g.sumMpa / g.tests).toFixed(2) : '0.00';
      const avgPct = g.pctCount ? (g.sumPct / g.pctCount).toFixed(1) : '0.0';
      return `<tr><td><strong>${escapeHtml(g.grade)}</strong></td><td>${g.tests}</td><td>${g.specimens}</td><td>${avgMpa}</td><td><strong>${avgPct}%</strong></td></tr>`;
    }).join('') || '<tr><td colspan="5">មិនទាន់មានទិន្នន័យ</td></tr>';
    $('mgmtSalesTbody').innerHTML = stats.bySalesperson.map(s => {
      const avgPct = s.pctCount ? (s.sumPct / s.pctCount).toFixed(1) : 0;
      const width = Math.min(100, Math.max(0, Number(avgPct)));
      return `<tr><td><strong>${escapeHtml(s.name)}</strong></td><td>${s.tests}</td><td>${s.specimens}</td><td>${avgPct}%</td><td style="width:120px;"><div class="bar-track"><div class="bar-fill" style="width:${width}%"></div></div></td></tr>`;
    }).join('') || '<tr><td colspan="5">មិនទាន់មានទិន្នន័យ</td></tr>';
    $('mgmtDailyTbody').innerHTML = stats.byDate.map(d => {
      const avgPct = d.pctCount ? (d.sumPct / d.pctCount).toFixed(1) : '0.0';
      return `<tr><td>${escapeHtml(d.date)}</td><td>${d.tests}</td><td>${d.specimens}</td><td><strong>${avgPct}%</strong></td></tr>`;
    }).join('') || '<tr><td colspan="4">មិនទាន់មានទិន្នន័យ</td></tr>';
  });

  $('btnExportMgmtXlsx').addEventListener('click', async () => {
    const pType = $('mgmtPeriodType').value;
    const pLabel = pType === 'all' ? 'All-Time' : $('mgmtPeriodValue').value;
    const periodTitle = pType === 'weekly'
      ? 'របាយការណ៍សង្ខេបប្រចាំសប្តាហ៍ជូនគណៈគ្រប់គ្រង'
      : (pType === 'monthly' ? 'របាយការណ៍សង្ខេបប្រចាំខែជូនគណៈគ្រប់គ្រង' : 'របាយការណ៍សរុបជូនគណៈគ្រប់គ្រង');

    await Excel.exportPeriodExcel(pType, {
      ...state.meta,
      periodTitle,
      periodLabel: pLabel,
      reportDate: pLabel
    }, getManagementFilteredEntries());
  });

  // ==================== TAB 4: SETTINGS, TELEGRAM EXCEL, MIX PRESETS & API CODE ====================
  function renderMixPresets() {
    const tbody = $('mixPresetTbody');
    tbody.innerHTML = '';
    state.mixRatios.forEach((m, idx) => {
      const tr = document.createElement('tr');
      const fields = ['strengthGrade', 'cementType', 'mixCement', 'mixStone', 'mixSand', 'mixWater', 'mixAdmixtureQty', 'mixAdmixtureName'];
      tr.innerHTML = fields.map(f => `
        <td><input data-idx="${idx}" data-field="${f}" value="${escapeHtml(m[f])}" style="width:${f.includes('Grade') || f.includes('Name') ? '68px' : '58px'}; padding:4px; text-align:center;" /></td>
      `).join('') + `<td><button type="button" class="btn btn-sm btn-danger mix-del" data-idx="${idx}">×</button></td>`;
      tbody.appendChild(tr);
    });

    tbody.querySelectorAll('input').forEach(inp => {
      inp.addEventListener('change', (e) => {
        const i = Number(e.target.dataset.idx);
        const f = e.target.dataset.field;
        state.mixRatios[i][f] = e.target.value;
        saveAll();
      });
    });
    tbody.querySelectorAll('.mix-del').forEach(btn => {
      btn.addEventListener('click', (e) => {
        state.mixRatios.splice(Number(e.target.dataset.idx), 1);
        saveAll();
        renderMixPresets();
      });
    });
  }

  $('btnAddMixRow').addEventListener('click', () => {
    state.mixRatios.push({
      id: `mr-${Date.now()}`,
      strengthGrade: 'C40',
      cementType: 'Conch',
      mixCement: 400,
      mixStone: 1050,
      mixSand: 860,
      mixWater: 120,
      mixAdmixtureQty: 4.0,
      mixAdmixtureName: 'G-230',
      defaultOther: 'ការដ្ឋាន'
    });
    saveAll();
    renderMixPresets();
  });

  $('sProvider').value = state.settings.provider || 'gemini';
  $('sModel').value = state.settings.model || 'gemini-2.5-flash';
  $('sApiKey').value = state.settings.apiKey || '';
  $('sBackendUrl').value = state.settings.backendUrl || '';

  $('sProvider').addEventListener('change', () => {
    $('sModel').value = $('sProvider').value === 'openai' ? 'gpt-4o' : 'gemini-2.5-flash';
  });

  $('btnSaveSettings').addEventListener('click', () => {
    state.settings = {
      provider: $('sProvider').value,
      model: $('sModel').value.trim() || 'gemini-2.5-flash',
      apiKey: $('sApiKey').value.trim(),
      backendUrl: $('sBackendUrl').value.trim()
    };
    saveAll();
    alert('បានរក្សាទុកការកំណត់ API រួចរាល់!');
  });

  $('telegramExcelInput').addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const rules = await Excel.parseTelegramExcelFile(file);
      if (!rules.length) {
        $('telegramImportResult').innerHTML = `<div class="alert alert-warn">រកមិនឃើញជួរសមាមាត្រលាយក្នុងឯកសារ Excel នេះទេ។</div>`;
        return;
      }
      state.telegramBatches = rules;
      // Merge unique strength grades into Mix Presets
      rules.forEach(rule => {
        const existingIdx = state.mixRatios.findIndex(m => m.strengthGrade.toUpperCase() === rule.strengthGrade.toUpperCase());
        if (existingIdx >= 0) state.mixRatios[existingIdx] = { ...state.mixRatios[existingIdx], ...rule };
        else state.mixRatios.push(rule);
      });
      saveAll();
      renderMixPresets();
      $('telegramImportResult').innerHTML = `<div class="alert alert-ok">✅ បាននាំចូលសមាមាត្រចំនួន ${rules.length} ជួរពី Excel Telegram រួចរាល់! AI Agent 2 នឹងប្រើទិន្នន័យនេះដោយស្វ័យប្រវត្តិ។</div>`;
    } catch (err) {
      $('telegramImportResult').innerHTML = `<div class="alert alert-warn">❌ ${escapeHtml(err.message)}</div>`;
    }
  });

  const SAMPLE_API_CODE = `// 1. បោះរូបភាពក្តារខៀនទៅឱ្យ AI ចាប់យកទិន្នន័យអក្សរខ្មែរ (POST /api/extract-whiteboard)
const formData = new FormData();
formData.append('image', whiteboardFile); // ឬផ្ញើ imageBase64
formData.append('provider', 'gemini');   // 'gemini' ឬ 'openai'

const ocrRes = await fetch('/api/extract-whiteboard', {
  method: 'POST',
  headers: { 'x-ai-api-key': 'YOUR_GEMINI_API_KEY' },
  body: formData
});
const { data } = await ocrRes.json();

// 2. បង្កើតឯកសារ Microsoft Excel ទម្រង់ដើម Auto-Merge Cell (POST /api/export-excel)
const excelRes = await fetch('/api/export-excel', {
  method: 'POST',
  headers: { 'Content-Type': 'application/json' },
  body: JSON.stringify({
    mode: 'daily', // 'daily' | 'weekly' | 'monthly'
    meta: {
      reportDate: '11/11/26',
      branch: 'បាត់ដំបង',
      branchCode: 'WH2',
      refCode: 'CMP-RPT-WH2-2026-11'
    },
    entries: [data]
  })
});
const xlsxBlob = await excelRes.blob();`;

  $('apiCodeDisplay').textContent = SAMPLE_API_CODE;
  $('btnCopyApiCode').addEventListener('click', async () => {
    await navigator.clipboard.writeText(SAMPLE_API_CODE);
    $('btnCopyApiCode').textContent = 'បានចម្លង ✓';
    setTimeout(() => { $('btnCopyApiCode').textContent = 'ចម្លងកូដ API'; }, 1800);
  });

  // ==================== INIT ====================
  updateHeaderPills();
  populateEntryForm({ reportDate: state.meta.isoDate, age: 7, other: 'ការដ្ឋាន', no: String(state.entries.length + 1) });
  renderDailyReport();
  renderMixPresets();
})();
