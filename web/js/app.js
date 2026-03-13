/*
  web/js/app.js
  Frontend controller for pywebview bridge.
  Pure UI/orchestration only; no business logic calculations here.
*/

(() => {
  'use strict';

  const PROJECT_ROOT_STORAGE_KEY = 'material-comparison-project-root';

  const TAB_CONFIG = {
    excel: {
      paneId: 'pane-excel',
      progressId: 'excel-pb',
      statusId: 'excel-status',
      logId: 'excel-log',
      runButtons: ['excel-confirm-yes-btn', 'excel-confirm-no-btn'],
      toastName: 'Excel to Slides',
    },
    mechanical: {
      paneId: 'pane-mechanical',
      progressId: 'mech-pb',
      statusId: 'mech-status',
      logId: 'mech-log',
      runButtons: ['mech-run-btn', 'mech-line-btn'],
      toastName: 'Mechanical Analysis',
    },
    chemistry: {
      paneId: 'pane-chemistry',
      progressId: 'chem-pb',
      statusId: 'chem-status',
      logId: 'chem-log',
      runButtons: ['chem-box-btn', 'chem-stat-btn', 'chem-sum-btn'],
      toastName: 'Chemistry Analysis',
    },
    cad: {
      paneId: 'pane-cad',
      progressId: 'cad-pb',
      statusId: 'cad-status',
      logId: 'cad-log',
      runButtons: ['cad-run-btn'],
      toastName: 'Copy CAD',
    },
    boxplots: {
      paneId: 'pane-boxplots',
      progressId: 'bp-pb',
      statusId: 'bp-status',
      logId: 'bp-log',
      runButtons: ['bp-run-btn'],
      toastName: 'Copy Boxplots',
    },
    build: {
      paneId: 'pane-build',
      progressId: 'build-pb',
      statusId: 'build-status',
      logId: 'build-log',
      runButtons: ['build-run-btn'],
      toastName: 'Copy Boxplots and CAD',
    },
    ml: {
      paneId: 'pane-ml',
      progressId: 'ml-pb',
      statusId: 'ml-status',
      logId: 'ml-log',
      runButtons: ['ml-run-btn'],
      toastName: 'ML Insights (Coming Soon)',
    },
  };

  const state = {
    activeTab: 'excel',
    projectRoot: '',
    running: {
      excel: false,
      mechanical: false,
      chemistry: false,
      cad: false,
      boxplots: false,
      build: false,
      ml: false,
    },
  };

  function byId(id) {
    return document.getElementById(id);
  }

  function setValueIfPresent(id, value) {
    const el = byId(id);
    if (el) el.value = value || '';
  }

  function persistProjectRoot(projectRoot) {
    try {
      if (projectRoot) {
        window.localStorage.setItem(PROJECT_ROOT_STORAGE_KEY, projectRoot);
      } else {
        window.localStorage.removeItem(PROJECT_ROOT_STORAGE_KEY);
      }
    } catch (_) {
      // Ignore storage failures; in-memory state still works.
    }
  }

  function readPersistedProjectRoot() {
    try {
      return window.localStorage.getItem(PROJECT_ROOT_STORAGE_KEY) || '';
    } catch (_) {
      return '';
    }
  }

  function syncProjectBanner(projectRoot) {
    const banner = byId('project-banner');
    const pathEl = byId('project-banner-path');
    const hasProject = !!projectRoot;
    if (pathEl) pathEl.textContent = projectRoot || '';
    if (banner) banner.classList.toggle('hidden', !hasProject);
  }

  function fmtError(err) {
    if (!err) return 'Unknown error';
    if (typeof err === 'string') return err;
    if (err.message) return err.message;
    return String(err);
  }

  function isPywebviewReady() {
    return !!(window.pywebview && window.pywebview.api);
  }

  async function waitForPywebview(timeoutMs = 5000) {
    if (isPywebviewReady()) return true;
    return await new Promise((resolve) => {
      let done = false;
      const finish = (ok) => {
        if (done) return;
        done = true;
        resolve(ok);
      };
      const timer = setTimeout(() => finish(false), timeoutMs);
      window.addEventListener('pywebviewready', () => {
        clearTimeout(timer);
        finish(true);
      }, { once: true });
    });
  }

  function parseNum(value, { required = false } = {}) {
    const s = String(value ?? '').trim();
    if (!s) {
      if (required) throw new Error('Please fill all required numeric fields.');
      return '';
    }
    const n = Number(s);
    if (!Number.isFinite(n)) {
      throw new Error(`Invalid numeric value: ${s}`);
    }
    return n;
  }

  function setRunning(tab, running, statusText = '') {
    state.running[tab] = running;
    const cfg = TAB_CONFIG[tab];
    if (!cfg) return;
    for (const btnId of cfg.runButtons) {
      const btn = byId(btnId);
      if (btn) btn.disabled = running;
    }
    if (statusText) setStatus(tab, statusText);
  }

  function setProgress(tab, pct) {
    const cfg = TAB_CONFIG[tab];
    if (!cfg) return;
    const el = byId(cfg.progressId);
    if (!el) return;
    const clamped = Math.max(0, Math.min(100, Number(pct) || 0));
    el.style.width = `${clamped}%`;
  }

  function setStatus(tab, text) {
    const cfg = TAB_CONFIG[tab];
    if (!cfg) return;
    const el = byId(cfg.statusId);
    if (el) el.textContent = text || 'Ready';
  }

  function appendLog(tab, msg, kind = 'info') {
    const cfg = TAB_CONFIG[tab];
    if (!cfg) return;
    const log = byId(cfg.logId);
    if (!log) return;

    const line = document.createElement('div');
    line.className = kind === 'error' ? 'c-err' : (kind === 'warn' ? 'c-warn' : (kind === 'ok' ? 'c-ok' : 'c-info'));

    const stamp = new Date().toLocaleTimeString();
    line.textContent = `[${stamp}] ${msg}`;
    log.appendChild(line);
    log.scrollTop = log.scrollHeight;
  }

  function appendTable(tab, payload) {
    const cfg = TAB_CONFIG[tab];
    if (!cfg) return;
    const log = byId(cfg.logId);
    if (!log) return;

    const wrap = document.createElement('div');
    wrap.className = 'console-table-wrap';

    if (payload?.title) {
      const title = document.createElement('div');
      title.className = 'console-table-title';
      title.textContent = payload.title;
      wrap.appendChild(title);
    }

    const table = document.createElement('table');
    table.className = 'console-table';

    const thead = document.createElement('thead');
    const headRow = document.createElement('tr');
    for (const col of payload?.columns || []) {
      const th = document.createElement('th');
      th.textContent = col;
      headRow.appendChild(th);
    }
    thead.appendChild(headRow);
    table.appendChild(thead);

    const tbody = document.createElement('tbody');
    for (const row of payload?.rows || []) {
      const tr = document.createElement('tr');
      for (const cell of row) {
        const td = document.createElement('td');
        td.textContent = cell;
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    wrap.appendChild(table);

    log.appendChild(wrap);
    log.scrollTop = log.scrollHeight;
  }

  function showToast(message, type = 'success', timeout = 3200) {
    const host = byId('toast-container');
    if (!host) return;

    const t = document.createElement('div');
    t.className = `toast ${type}`;
    t.textContent = message;
    host.appendChild(t);

    setTimeout(() => {
      t.classList.add('removing');
      setTimeout(() => t.remove(), 220);
    }, timeout);
  }

  function activateTab(tabName) {
    state.activeTab = tabName;

    document.querySelectorAll('.nav-btn').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.tab === tabName);
    });

    document.querySelectorAll('.tab-pane').forEach((pane) => {
      pane.classList.remove('active');
    });

    const pane = byId(`pane-${tabName}`);
    if (pane) pane.classList.add('active');
  }

  async function browseFolder(targetInputId) {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const path = await window.pywebview.api.browse_folder();
      if (path) {
        const el = byId(targetInputId);
        if (el) el.value = path;
      }
    } catch (err) {
      showToast(`Folder browse failed: ${fmtError(err)}`, 'error');
    }
  }

  async function browseFile(targetInputId, fileTypes = []) {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const path = await window.pywebview.api.browse_file(fileTypes);
      if (path) {
        const el = byId(targetInputId);
        if (el) el.value = path;
      }
    } catch (err) {
      showToast(`File browse failed: ${fmtError(err)}`, 'error');
    }
  }

  async function runExcelToPpt() {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const projectRoot = byId('excel-project-root')?.value?.trim() || '';
      if (!projectRoot) throw new Error('Create the material_comparision project first.');
      setRunning('excel', true, 'Starting...');
      setProgress('excel', 5);
      appendLog('excel', 'Dispatching Excel → PPT task...', 'info');
      await window.pywebview.api.run_excel_to_ppt_project(projectRoot);
    } catch (err) {
      setRunning('excel', false);
      setProgress('excel', 0);
      setStatus('excel', 'Error');
      appendLog('excel', fmtError(err), 'error');
      showToast(fmtError(err), 'error');
    }
  }

  function buildMechanicalPayload() {
    return {
      folder: byId('mech-folder')?.value?.trim() || '',
      thickness_min: parseNum(byId('mech-t-min')?.value, { required: true }),
      thickness_max: parseNum(byId('mech-t-max')?.value, { required: true }),
      yp_min: parseNum(byId('mech-yp-min')?.value),
      yp_max: parseNum(byId('mech-yp-max')?.value),
      ts_min: parseNum(byId('mech-ts-min')?.value),
      ts_max: parseNum(byId('mech-ts-max')?.value),
      el_min: parseNum(byId('mech-el-min')?.value),
      el_max: parseNum(byId('mech-el-max')?.value),
      boxplot_width: parseNum(byId('mech-bw')?.value || '10', { required: true }),
      boxplot_height: parseNum(byId('mech-bh')?.value || '2.5', { required: true }),
      ascending: (byId('mech-sort')?.value || 'desc') === 'asc',
      output_grade: byId('mech-export-grade')?.value?.trim() || '',
      output_current_process_path: byId('mech-export-current')?.value?.trim() || '',
      project_root: byId('mech-project-root')?.value?.trim() || '',
    };
  }

  async function runMechanicalBoxplots() {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const p = buildMechanicalPayload();
      if (!p.folder) throw new Error('Please select an input folder for mechanical analysis.');
      if (!p.output_grade) throw new Error('Please enter Grade for the centralized Mechanical output folder.');
      setRunning('mechanical', true, 'Starting boxplot workflow...');
      setProgress('mechanical', 5);
      appendLog('mechanical', 'Dispatching mechanical boxplots task...', 'info');
      await window.pywebview.api.run_mechanical_boxplots(p);
    } catch (err) {
      setRunning('mechanical', false);
      setProgress('mechanical', 0);
      setStatus('mechanical', 'Error');
      appendLog('mechanical', fmtError(err), 'error');
      showToast(fmtError(err), 'error');
    }
  }

  async function runMechanicalLineGraphs() {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const p = buildMechanicalPayload();
      if (!p.folder) throw new Error('Please select an input folder for mechanical analysis.');
      if (!p.output_grade) throw new Error('Please enter Grade for the centralized Mechanical output folder.');
      setRunning('mechanical', true, 'Starting line graph workflow...');
      setProgress('mechanical', 5);
      appendLog('mechanical', 'Dispatching mechanical line graphs task...', 'info');
      await window.pywebview.api.run_mechanical_linegraphs(p);
    } catch (err) {
      setRunning('mechanical', false);
      setProgress('mechanical', 0);
      setStatus('mechanical', 'Error');
      appendLog('mechanical', fmtError(err), 'error');
      showToast(fmtError(err), 'error');
    }
  }

  async function openDocs() {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const result = await window.pywebview.api.open_docs();
      if (result?.error) {
        throw new Error(result.error);
      }
      showToast('Opened documentation in your system viewer.', 'success');
    } catch (err) {
      showToast(`Could not open docs: ${fmtError(err)}`, 'error');
    }
  }

  async function createProjectFolder() {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const parentDir = await window.pywebview.api.browse_folder();
      if (!parentDir) return;
      const result = await window.pywebview.api.create_project_folder(parentDir);
      if (result?.error) throw new Error(result.error);
      const projectRoot = result?.project_root || '';
      if (projectRoot) {
        setProjectRootAcrossUi(projectRoot);
      }
      showToast('Project folder and template files created successfully.', 'success');
    } catch (err) {
      showToast(`Could not create project folder and template files: ${fmtError(err)}`, 'error');
    }
  }

  function setProjectRootAcrossUi(projectRoot) {
    state.projectRoot = projectRoot || '';
    persistProjectRoot(state.projectRoot);
    setValueIfPresent('excel-project-root', projectRoot);
    setValueIfPresent('templates-project-root', projectRoot);
    setValueIfPresent('build-project-root', projectRoot);
    setValueIfPresent('mech-project-root', projectRoot);
    syncProjectBanner(state.projectRoot);
    setTemplatesPartsReady(false);
    const excelYesBtn = byId('excel-confirm-yes-btn');
    const excelNoBtn = byId('excel-confirm-no-btn');
    if (excelYesBtn) excelYesBtn.disabled = !projectRoot;
    if (excelNoBtn) excelNoBtn.disabled = !projectRoot;
    const nxYesBtn = byId('templates-parts-confirm-btn');
    const nxNoBtn = byId('templates-parts-open-btn');
    if (nxYesBtn) nxYesBtn.disabled = !projectRoot;
    if (nxNoBtn) nxNoBtn.disabled = !projectRoot;
  }

  function clearProjectRootAcrossUi() {
    setProjectRootAcrossUi('');
  }

  async function openActiveProjectRoot() {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const projectRoot = state.projectRoot || '';
      if (!projectRoot) throw new Error('No active project root is set.');
      const result = await window.pywebview.api.open_project_root(projectRoot);
      if (result?.error) throw new Error(result.error);
      showToast('Opened active project root folder.', 'success');
    } catch (err) {
      showToast(`Could not open project root: ${fmtError(err)}`, 'error');
    }
  }

  function resetProjectRoot() {
    clearProjectRootAcrossUi();
    showToast('Active project root was reset.', 'success');
  }

  function setTemplatesPartsReady(ready) {
    const options = byId('templates-script-options');
    const writeBtn = byId('templates-write-nx-btn');
    if (options) options.style.display = ready ? '' : 'none';
    if (writeBtn) writeBtn.disabled = !ready;
  }

  function confirmTemplatesPartsReady() {
    const projectRoot = byId('templates-project-root')?.value?.trim() || '';
    if (!projectRoot) {
      showToast('Create or choose the material_comparision project root first.', 'error');
      return;
    }
    setTemplatesPartsReady(true);
  }

  async function openTemplatesModelPartsList() {
    const projectRoot = byId('templates-project-root')?.value?.trim() || '';
    if (!projectRoot) {
      showToast('Create the material_comparision project first.', 'error');
      return;
    }
    setTemplatesPartsReady(false);
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const result = await window.pywebview.api.open_project_model_parts_list(projectRoot);
      if (result?.error) throw new Error(result.error);
      showToast('Opened model_parts_list.xlsx for editing.', 'success');
    } catch (err) {
      showToast(`Could not open model_parts_list.xlsx: ${fmtError(err)}`, 'error');
    }
  }

  async function confirmExcelProjectReady(isReady) {
    const projectRoot = byId('excel-project-root')?.value?.trim() || '';
    if (!projectRoot) {
      showToast('Create the material_comparision project first.', 'error');
      return;
    }
    if (isReady) {
      await runExcelToPpt();
      return;
    }
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const result = await window.pywebview.api.open_project_model_parts_list(projectRoot);
      if (result?.error) throw new Error(result.error);
      showToast('Opened model_parts_list.xlsx for editing.', 'success');
    } catch (err) {
      showToast(`Could not open model_parts_list.xlsx: ${fmtError(err)}`, 'error');
    }
  }

  async function downloadNxScriptsBundle() {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const scriptType = byId('templates-script-type')?.value || 'component';
      const vehiclePart = byId('templates-vehicle-part')?.value?.trim() || '';
      const projectRoot = byId('templates-project-root')?.value?.trim() || '';
      if (!projectRoot) throw new Error('Please select the material_comparision project root.');
      const result = await window.pywebview.api.write_nx_bundle_into_project(projectRoot, scriptType, vehiclePart, '');
      if (result?.error) throw new Error(result.error);
      showToast('NX files written into the project successfully.', 'success');
    } catch (err) {
      showToast(`Could not write NX files into project: ${fmtError(err)}`, 'error');
    }
  }

  function syncTemplatesScriptUi() {
    const scriptType = byId('templates-script-type')?.value || 'component';
    const showVehicle = scriptType === 'vehicle';
    const vehicleField = byId('templates-vehicle-field');
    const vehicleNote = byId('templates-vehicle-note');
    if (vehicleField) vehicleField.style.display = showVehicle ? '' : 'none';
    if (vehicleNote) vehicleNote.style.display = showVehicle ? '' : 'none';
  }

  function buildChemPayloadBase() {
    return {
      folder: byId('chem-folder')?.value?.trim() || '',
      width: parseNum(byId('chem-w')?.value || '5', { required: true }),
      height: parseNum(byId('chem-h')?.value || '5', { required: true }),
    };
  }

  async function runChemBoxplots() {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const p = buildChemPayloadBase();
      if (!p.folder) throw new Error('Please select an input folder for chemistry analysis.');
      setRunning('chemistry', true, 'Starting chemistry boxplots...');
      setProgress('chemistry', 5);
      appendLog('chemistry', 'Dispatching chemistry boxplots task...', 'info');
      await window.pywebview.api.run_chemistry_boxplots(p);
    } catch (err) {
      setRunning('chemistry', false);
      setProgress('chemistry', 0);
      setStatus('chemistry', 'Error');
      appendLog('chemistry', fmtError(err), 'error');
      showToast(fmtError(err), 'error');
    }
  }

  async function runChemStatlines() {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const p = buildChemPayloadBase();
      if (!p.folder) throw new Error('Please select an input folder for chemistry analysis.');
      p.refs = {
        c: parseNum(byId('chem-ref-c')?.value),
        si: parseNum(byId('chem-ref-si')?.value),
        mn: parseNum(byId('chem-ref-mn')?.value),
        p: parseNum(byId('chem-ref-p')?.value),
        s: parseNum(byId('chem-ref-s')?.value),
        ceq: parseNum(byId('chem-ref-ceq')?.value),
      };
      setRunning('chemistry', true, 'Starting chemistry stat lines...');
      setProgress('chemistry', 5);
      appendLog('chemistry', 'Dispatching chemistry stat-lines task...', 'info');
      await window.pywebview.api.run_chemistry_statlines(p);
    } catch (err) {
      setRunning('chemistry', false);
      setProgress('chemistry', 0);
      setStatus('chemistry', 'Error');
      appendLog('chemistry', fmtError(err), 'error');
      showToast(fmtError(err), 'error');
    }
  }

  async function runChemSummary() {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const folder = byId('chem-folder')?.value?.trim() || '';
      if (!folder) throw new Error('Please select an input folder for chemistry analysis.');
      setRunning('chemistry', true, 'Generating chemistry summary table...');
      setProgress('chemistry', 5);
      appendLog('chemistry', 'Dispatching chemistry summary task...', 'info');
      await window.pywebview.api.run_chemistry_summary({ folder });
    } catch (err) {
      setRunning('chemistry', false);
      setProgress('chemistry', 0);
      setStatus('chemistry', 'Error');
      appendLog('chemistry', fmtError(err), 'error');
      showToast(fmtError(err), 'error');
    }
  }

  async function runCopyCad() {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const pptxIn = byId('cad-pptx')?.value?.trim() || '';
      const imgDir = byId('cad-imgdir')?.value?.trim() || '';
      const logLevel = byId('cad-loglevel')?.value || 'INFO';
      if (!pptxIn || !imgDir) throw new Error('Please select both input PPTX and images folder.');

      setRunning('cad', true, 'Starting CAD image insertion...');
      setProgress('cad', 5);
      appendLog('cad', 'Dispatching Copy CAD task...', 'info');

      await window.pywebview.api.run_copy_cad({
        pptx_in: pptxIn,
        img_dir: imgDir,
        log_level: logLevel,
      });
    } catch (err) {
      setRunning('cad', false);
      setProgress('cad', 0);
      setStatus('cad', 'Error');
      appendLog('cad', fmtError(err), 'error');
      showToast(fmtError(err), 'error');
    }
  }

  async function runCopyBoxplots() {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const pptxIn = byId('bp-pptx')?.value?.trim() || '';
      const gradesRoot = byId('bp-gradesdir')?.value?.trim() || '';
      const logLevel = byId('bp-loglevel')?.value || 'INFO';
      if (!pptxIn) throw new Error('Please select input PPTX.');

      setRunning('boxplots', true, 'Starting boxplots insertion...');
      setProgress('boxplots', 5);
      appendLog('boxplots', 'Dispatching Copy Boxplots task...', 'info');

      await window.pywebview.api.run_copy_boxplots({
        pptx_in: pptxIn,
        grades_root: gradesRoot,
        log_level: logLevel,
      });
    } catch (err) {
      setRunning('boxplots', false);
      setProgress('boxplots', 0);
      setStatus('boxplots', 'Error');
      appendLog('boxplots', fmtError(err), 'error');
      showToast(fmtError(err), 'error');
    }
  }

  async function runBuildPresentation() {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const projectRoot = byId('build-project-root')?.value?.trim() || '';
      const logLevel = byId('build-loglevel')?.value || 'INFO';
      if (!projectRoot) throw new Error('Please select the material_comparision project root.');

      setRunning('build', true, 'Building presentation...');
      setProgress('build', 5);
      appendLog('build', 'Dispatching Build Presentation task...', 'info');

      await window.pywebview.api.build_presentation(projectRoot, logLevel);
    } catch (err) {
      setRunning('build', false);
      setProgress('build', 0);
      setStatus('build', 'Error');
      appendLog('build', fmtError(err), 'error');
      showToast(fmtError(err), 'error');
    }
  }

  async function runMlInsights() {
    try {
      if (!(await waitForPywebview())) throw new Error('PyWebView bridge not ready.');
      const folder = byId('ml-folder')?.value?.trim() || '';
      if (!folder) throw new Error('Please select an input folder for ML Insights (Coming Soon).');

      const payload = {
        folder,
        thickness_min: parseNum(byId('ml-t-min')?.value, { required: true }),
        thickness_max: parseNum(byId('ml-t-max')?.value, { required: true }),
        yp_min: parseNum(byId('ml-yp-min')?.value),
        yp_max: parseNum(byId('ml-yp-max')?.value),
        ts_min: parseNum(byId('ml-ts-min')?.value),
        ts_max: parseNum(byId('ml-ts-max')?.value),
        el_min: parseNum(byId('ml-el-min')?.value),
        el_max: parseNum(byId('ml-el-max')?.value),
      };

      setRunning('ml', true, 'Starting ML workflow (coming soon)...');
      setProgress('ml', 5);
      appendLog('ml', 'Dispatching ML Insights (Coming Soon) task...', 'info');

      await window.pywebview.api.run_ml_insights(payload);
    } catch (err) {
      setRunning('ml', false);
      setProgress('ml', 0);
      setStatus('ml', 'Error');
      appendLog('ml', fmtError(err), 'error');
      showToast(fmtError(err), 'error');
    }
  }

  function clearLog(tab) {
    const cfg = TAB_CONFIG[tab];
    if (!cfg) return;
    const log = byId(cfg.logId);
    if (log) log.innerHTML = '';
  }

  function wireConsoleResizers() {
    document.querySelectorAll('.console-resizer').forEach((handle) => {
      handle.addEventListener('mousedown', (event) => {
        event.preventDefault();
        const wrapper = handle.closest('.console-wrapper');
        if (!wrapper) return;

        const startY = event.clientY;
        const startHeight = wrapper.getBoundingClientRect().height;
        const minHeight = 120;
        const maxHeight = Math.max(minHeight, Math.floor(window.innerHeight * 0.55));

        const onMove = (moveEvent) => {
          const delta = moveEvent.clientY - startY;
          const nextHeight = Math.max(minHeight, Math.min(maxHeight, startHeight - delta));
          wrapper.style.height = `${nextHeight}px`;
        };

        const onUp = () => {
          document.removeEventListener('mousemove', onMove);
          document.removeEventListener('mouseup', onUp);
          document.body.style.userSelect = '';
          document.body.style.cursor = '';
        };

        document.body.style.userSelect = 'none';
        document.body.style.cursor = 'ns-resize';
        document.addEventListener('mousemove', onMove);
        document.addEventListener('mouseup', onUp);
      });
    });
  }

  function handlePyEvent(payload) {
    const tab = payload?.tab;
    const event = payload?.event;
    const data = payload?.data;

    if (!TAB_CONFIG[tab]) return;

    if (event === 'progress') {
      setProgress(tab, data?.pct ?? 0);
      if (data?.msg) setStatus(tab, data.msg);
      return;
    }

    if (event === 'log') {
      const text = String(data ?? '');
      const lowered = text.toLowerCase();
      const kind = lowered.includes('[error]') ? 'error' : (lowered.includes('warning') ? 'warn' : 'info');
      appendLog(tab, text, kind);
      return;
    }

    if (event === 'table') {
      appendTable(tab, data || {});
      return;
    }

    if (event === 'done') {
      const status = data?.status || 'success';
      setRunning(tab, false, status === 'success' ? 'Completed' : 'Completed with issues');
      if (status === 'success') {
        appendLog(tab, `${TAB_CONFIG[tab].toastName} completed successfully.`, 'ok');
        showToast(`${TAB_CONFIG[tab].toastName} completed.`, 'success');
      } else if (status === 'partial') {
        const reason = String(data?.partial_reason || '').trim();
        appendLog(tab, `${TAB_CONFIG[tab].toastName} finished with issues.`, 'warn');
        if (reason) {
          appendLog(tab, `Reason: ${reason}`, 'warn');
        }
        showToast(
          reason
            ? `${TAB_CONFIG[tab].toastName} finished with issues: ${reason}`
            : `${TAB_CONFIG[tab].toastName} finished with issues.`,
          'warning',
          5000,
        );
      } else {
        appendLog(tab, `${TAB_CONFIG[tab].toastName} failed.`, 'error');
        showToast(`${TAB_CONFIG[tab].toastName} failed.`, 'error');
      }
      return;
    }

    if (event === 'error') {
      setRunning(tab, false, 'Error');
      setProgress(tab, 0);
      const msg = fmtError(data);
      appendLog(tab, msg, 'error');
      showToast(msg, 'error');
    }
  }

  function wireNavigation() {
    document.querySelectorAll('.nav-btn').forEach((btn) => {
      btn.addEventListener('click', () => activateTab(btn.dataset.tab));
    });
  }

  function initDefaults() {
    activateTab('templates');
    Object.keys(TAB_CONFIG).forEach((tab) => {
      setProgress(tab, 0);
      setStatus(tab, 'Ready');
    });

    appendLog('excel', 'UI initialized. Select files and start the workflow.', 'info');
    syncTemplatesScriptUi();
    setTemplatesPartsReady(false);
    const excelYesBtn = byId('excel-confirm-yes-btn');
    const excelNoBtn = byId('excel-confirm-no-btn');
    if (excelYesBtn) excelYesBtn.disabled = true;
    if (excelNoBtn) excelNoBtn.disabled = true;
    const nxYesBtn = byId('templates-parts-confirm-btn');
    const nxNoBtn = byId('templates-parts-open-btn');
    if (nxYesBtn) nxYesBtn.disabled = true;
    if (nxNoBtn) nxNoBtn.disabled = true;
    syncProjectBanner('');

    const savedProjectRoot = readPersistedProjectRoot().trim();
    if (savedProjectRoot) {
      setProjectRootAcrossUi(savedProjectRoot);
    }
  }

  function exposeGlobals() {
    window.browseFolder = browseFolder;
    window.browseFile = browseFile;
    window.runExcelToPpt = runExcelToPpt;
    window.runMechanicalBoxplots = runMechanicalBoxplots;
    window.runMechanicalLineGraphs = runMechanicalLineGraphs;
    window.openDocs = openDocs;
    window.createProjectFolder = createProjectFolder;
    window.openActiveProjectRoot = openActiveProjectRoot;
    window.resetProjectRoot = resetProjectRoot;
    window.confirmExcelProjectReady = confirmExcelProjectReady;
    window.confirmTemplatesPartsReady = confirmTemplatesPartsReady;
    window.openTemplatesModelPartsList = openTemplatesModelPartsList;
    window.downloadNxScriptsBundle = downloadNxScriptsBundle;
    window.runChemBoxplots = runChemBoxplots;
    window.runChemStatlines = runChemStatlines;
    window.runChemSummary = runChemSummary;
    window.runCopyCad = runCopyCad;
    window.runCopyBoxplots = runCopyBoxplots;
    window.runBuildPresentation = runBuildPresentation;
    window.runMlInsights = runMlInsights;
    window.clearLog = clearLog;

    // Called from Python via window.evaluate_js(...)
    window.__pyEvent = handlePyEvent;
  }

  document.addEventListener('DOMContentLoaded', async () => {
    wireNavigation();
    wireConsoleResizers();
    exposeGlobals();
    byId('templates-script-type')?.addEventListener('change', syncTemplatesScriptUi);
    initDefaults();
  });
})();
