// 本機護理師排班系統主程式
(function () {
  'use strict';

  const STORAGE_KEY = 'nurse_scheduler_state_v2';

  let appState = null;
  let lastEval = null;
  let undoStack = [];
  let activeBrush = null; // null = 選取模式；或 'A','E','N','O','R1','C8','O8','A.','','__LOCK__'
  let selectedCell = null; // { staffIdx, dayIdx }
  let selectedRange = null; // { s1, s2, d1, d2 } 滑鼠框選矩形區域
  let isDraggingCells = false;
  let dragStart = null;
  let dragEnd = null;
  let suppressNextCellClick = false;
  let selectedRows = new Set(); // 像 Excel 一樣選取整列（staffIdx）
  let selectedCols = new Set(); // 像 Excel 一樣選取整欄（dayIdx）
  let lastSelectedRow = null;
  let lastSelectedCol = null;
  let activeSideTab = 'all'; // 'all' | 'error' | 'warn' | 'info'
  let groupFilter = 'ALL';
  let showCycles = false;
  let editingStaffIdx = -1;

  function ensureLockedGrid() {
    if (!appState || !appState.staff) return [];
    const days = (lastEval && lastEval.cal && lastEval.cal.daysInMonth) ||
      (appState.grid && appState.grid[0] ? appState.grid[0].length : 31);
    if (!Array.isArray(appState.lockedGrid) || appState.lockedGrid.length !== appState.staff.length) {
      appState.lockedGrid = appState.staff.map(() => new Array(days).fill(false));
    } else {
      for (let i = 0; i < appState.staff.length; i++) {
        if (!Array.isArray(appState.lockedGrid[i]) || appState.lockedGrid[i].length !== days) {
          const old = Array.isArray(appState.lockedGrid[i]) ? appState.lockedGrid[i] : [];
          appState.lockedGrid[i] = Array.from({ length: days }, (_, d) => !!old[d]);
        }
      }
    }
    return appState.lockedGrid;
  }

  function isCellLocked(s, d) {
    const lg = ensureLockedGrid();
    return !!(lg[s] && lg[s][d]);
  }

  function getRangeCells(r) {
    if (!r || !appState) return [];
    const sLo = Math.min(r.s1, r.s2);
    const sHi = Math.max(r.s1, r.s2);
    const dLo = Math.min(r.d1, r.d2);
    const dHi = Math.max(r.d1, r.d2);
    const cells = [];
    for (let s = sLo; s <= sHi; s++) {
      const p = appState.staff[s];
      if (!p) continue;
      if (groupFilter !== 'ALL' && p.group !== groupFilter) continue;
      for (let d = dLo; d <= dHi; d++) {
        cells.push({ staffIdx: s, dayIdx: d });
      }
    }
    return cells;
  }

  function applyRangeHighlight(r) {
    const pane = document.getElementById('gridPane');
    if (!pane) return;
    pane.querySelectorAll('td.day-cell.cell-in-range').forEach(td => td.classList.remove('cell-in-range'));
    if (!r) return;
    const cells = getRangeCells(r);
    for (const c of cells) {
      const td = document.getElementById(`cell_${c.staffIdx}_${c.dayIdx}`);
      if (td) td.classList.add('cell-in-range');
    }
  }

  function showToast(msg, duration) {
    const el = document.getElementById('toast');
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(el._timer);
    el._timer = setTimeout(() => el.classList.remove('show'), duration || 2800);
  }

  function pushUndo() {
    if (!appState) return;
    undoStack.push(JSON.stringify({ grid: appState.grid, lockedGrid: ensureLockedGrid() }));
    if (undoStack.length > 40) undoStack.shift();
    document.getElementById('btnUndo').disabled = false;
  }

  function saveLocal() {
    if (!appState) return;
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(appState));
    } catch (e) {
      // ignore quota error
    }
  }

  function shiftClassName(code) {
    if (code === 'A.') return 'sh-ADot';
    if (!code) return '';
    return 'sh-' + code;
  }

  function renderEmptyState() {
    document.getElementById('monthPill').textContent = '尚未匯入預班表';
    document.getElementById('btnRoles').disabled = true;
    document.getElementById('btnAuto').disabled = true;
    document.getElementById('btnUndo').disabled = true;
    document.getElementById('btnExport').disabled = true;
    document.getElementById('btnSettings').disabled = true;
    document.getElementById('btnClear').disabled = true;
    document.getElementById('statusPills').innerHTML =
      '<span class="stat-chip">請先匯入當月預班表（.xlsx）以開始排班</span>';

    const hasSaved = !!localStorage.getItem(STORAGE_KEY);
    document.getElementById('gridPane').innerHTML = `
      <div class="landing-wrap">
        <div class="landing-card" id="dropZone">
          <div class="landing-icon">📂</div>
          <div class="landing-title">請匯入當月預班表</div>
          <div class="landing-desc">
            點擊下方按鈕選擇 Excel 檔案（<code>.xlsx</code>），或直接將預班表檔案拖拉到此處。<br>
            匯入後系統會自動帶入同仁名單、R1 預休、O8 公假與月底班。
          </div>
          <div class="landing-actions">
            <button class="btn btn-primary" id="landingImportBtn" style="padding:10px 22px;font-size:14px">📂 選擇預班表 Excel (.xlsx)</button>
            ${hasSaved ? '<button class="btn btn-light" id="landingRestoreBtn" style="padding:10px 18px;font-size:13px">↩ 恢復上次進度</button>' : ''}
          </div>
          <div class="landing-steps">
            <span class="landing-step"><span class="landing-step-num">1</span> 匯入預班表</span>
            <span>→</span>
            <span class="landing-step"><span class="landing-step-num">2</span> 一鍵自動試排</span>
            <span>→</span>
            <span class="landing-step"><span class="landing-step-num">3</span> 微調並匯出 Excel</span>
          </div>
        </div>
      </div>
    `;

    document.getElementById('sideBody').innerHTML =
      '<div class="empty-state" style="color:#64748b">匯入預班表後，這裡會即時顯示所有紅燈必改與黃燈提醒。</div>';
    document.getElementById('tabAll').textContent = '全部';
    document.getElementById('tabErr').textContent = '🔴 紅燈';
    document.getElementById('tabWarn').textContent = '🟡 黃燈';

    // 綁定空白頁按鈕與拖拉匯入
    document.getElementById('landingImportBtn').addEventListener('click', () => {
      document.getElementById('fileInput').value = '';
      document.getElementById('fileInput').click();
    });
    const restoreBtn = document.getElementById('landingRestoreBtn');
    if (restoreBtn) {
      restoreBtn.addEventListener('click', () => {
        try {
          const saved = localStorage.getItem(STORAGE_KEY);
          if (saved) {
            appState = JSON.parse(saved);
            renderAll();
            showToast('已恢復上次編輯進度');
          }
        } catch (e) {
          showToast('讀取暫存失敗');
        }
      });
    }
    const dz = document.getElementById('dropZone');
    dz.addEventListener('dragover', (e) => { e.preventDefault(); dz.classList.add('dragover'); });
    dz.addEventListener('dragleave', () => dz.classList.remove('dragover'));
    dz.addEventListener('drop', (e) => {
      e.preventDefault();
      dz.classList.remove('dragover');
      const file = e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) handleImportFile(file);
    });
  }

  async function handleImportFile(file) {
    try {
      const imported = await window.NurseExcelIO.importExcelFile(file, appState ? appState.year : 2027);
      undoStack = [];
      selectedRange = null;
      selectedRows.clear();
      selectedCols.clear();
      lastSelectedRow = null;
      lastSelectedCol = null;
      appState = {
        year: imported.year,
        rocYear: imported.rocYear,
        month: imported.month,
        cycleAnchorDate: (appState && appState.cycleAnchorDate) || '2026-12-28',
        holidays: imported.holidays,
        dayNotes: imported.dayNotes,
        dailyTargets: (appState && appState.dailyTargets) || { A: 13, E: 13, N: 8 },
        allowCrossGroup: true,
        staff: imported.staff,
        preGrid: imported.preGrid,
        grid: imported.grid,
        lockedGrid: imported.staff.map(() => new Array(imported.grid[0] ? imported.grid[0].length : 31).fill(false))
      };
      saveLocal();
      renderAll();
      showToast(`已成功匯入「${file.name}」（工作表：${imported.importedSheetName}，共 ${imported.staff.length} 人）`, 3600);
    } catch (err) {
      alert('匯入失敗：' + err.message);
    }
  }

  function renderAll() {
    if (!appState) {
      renderEmptyState();
      return;
    }
    const R = window.NurseRules;
    lastEval = R.evaluateSchedule(appState);

    // 啟用工具列按鈕
    document.getElementById('btnRoles').disabled = false;
    document.getElementById('btnAuto').disabled = false;
    document.getElementById('btnExport').disabled = false;
    document.getElementById('btnSettings').disabled = false;
    document.getElementById('btnClear').disabled = false;
    document.getElementById('btnUndo').disabled = undoStack.length === 0;

    // 更新頂部月份資訊
    const rocY = appState.rocYear || (appState.year - 1911);
    document.getElementById('monthPill').textContent =
      `${rocY}年${appState.month}月（應休 ${lastEval.baseOffTarget} 天・${appState.staff.length} 人）`;

    renderSummaryStrip();
    renderTable();
    renderSidePanel();
  }

  function renderSummaryStrip() {
    const s = lastEval.summary;
    const el = document.getElementById('statusPills');
    el.innerHTML = `
      <span class="stat-chip ${s.errorCount === 0 ? 'ok' : 'err'}">
        ${s.errorCount === 0 ? '✅ 紅燈違規 0 筆' : `🔴 紅燈必改 ${s.errorCount} 筆`}
      </span>
      <span class="stat-chip ${s.warnCount === 0 ? 'ok' : 'warn'}">
        🟡 黃燈提醒 ${s.warnCount} 筆
      </span>
      <span class="stat-chip ${s.perfectDays === s.totalDays ? 'ok' : ''}">
        📅 人力達標 ${s.perfectDays}/${s.totalDays} 天
      </span>
      <span class="stat-chip">
        🏖️ 假日休假：均 ${s.avgHolidayOff} 天（${s.minHolidayOff}~${s.maxHolidayOff}）
      </span>
    `;
  }

  function renderTable() {
    const R = window.NurseRules;
    const { year, month, holidays, dayNotes, staff, grid } = appState;
    const daysInMonth = lastEval.cal.daysInMonth;
    const holidaySet = new Set(holidays || []);
    const targets = appState.dailyTargets || { A: 13, E: 13, N: 8 };
    const nextM = (month % 12) + 1;

    let html = '<table class="sched-table"><thead>';

    // Row 1: 日期（點擊選取整欄，像 Excel 欄標）
    html += '<tr class="row-date">';
    html += '<th class="col-id" rowspan="6" data-clear-sel="1" style="cursor:pointer" title="點擊清除整列／整欄選取（或按 Esc）">編號</th>';
    html += '<th class="col-name" rowspan="6">姓名<div style="font-size:10px;color:#64748b;font-weight:400">(點姓名設定)</div></th>';
    html += '<th class="col-prev">日期</th>';
    for (let d = 0; d < daysInMonth; d++) {
      const isHol = holidaySet.has(d + 1);
      const colSelCls = selectedCols.has(d) ? 'col-selected-head' : '';
      html += `<th class="${isHol ? 'day-holiday-head' : ''} ${colSelCls}" data-sel-col="${d}" title="點擊選取整欄檢視（Ctrl 複選、Shift 連選）">${month}/${d + 1}</th>`;
    }
    html += `<th class="col-next" rowspan="6">${nextM}月</th>`;
    html += '<th class="col-stat" rowspan="6">休假</th>';
    html += '<th class="col-stat" rowspan="6">假日</th>';
    html += '<th class="col-stat" rowspan="6">R1</th>';
    html += '<th class="col-stat" rowspan="6">O</th>';
    html += '<th class="col-stat" rowspan="6">A</th>';
    html += '<th class="col-stat" rowspan="6">E</th>';
    html += '<th class="col-stat" rowspan="6">N</th>';
    if (showCycles) {
      for (const cy of lastEval.cal.cycles) {
        html += `<th class="col-cycle" rowspan="6" title="${cy.label}">第${cy.index}週期<br><span style="font-weight:400;font-size:9.5px">${R.formatMD(cy.start)}~${R.formatMD(cy.end)}</span></th>`;
      }
    }
    html += '</tr>';

    // Row 2: 星期（點擊切換假日／非假日）
    html += '<tr class="row-dow"><th class="col-prev">星期</th>';
    for (let d = 0; d < daysInMonth; d++) {
      const dt = R.makeDate(year, month, d + 1);
      const isHol = holidaySet.has(d + 1);
      const colSelCls = selectedCols.has(d) ? 'col-selected' : '';
      html += `<th class="${isHol ? 'day-holiday-head' : ''} ${colSelCls}" data-col-d="${d}" data-toggle-hol="${d + 1}" title="點擊切換假日／非假日">${R.getWeekdayZh(dt).replace('週', '')}${isHol ? '休' : ''}</th>`;
    }
    html += '</tr>';

    // Row 3: A 統計
    html += `<tr class="row-cnt-a"><th class="col-prev">A (${targets.A})</th>`;
    for (let d = 0; d < daysInMonth; d++) {
      const ds = lastEval.dailyStats[d];
      const bad = ds.A !== targets.A;
      const leadCls = ds.leadersA < 1 ? 'zero' : '';
      const colSelCls = selectedCols.has(d) ? 'col-selected' : '';
      html += `<th class="${bad ? 'cnt-bad' : 'cnt-ok'} ${colSelCls}" data-col-d="${d}" title="白班 ${ds.A} 人｜Leader ${ds.leadersA} 人">${ds.A}<span class="leader-badge ${leadCls}">★${ds.leadersA}</span></th>`;
    }
    html += '</tr>';

    // Row 4: E 統計
    html += `<tr class="row-cnt-e"><th class="col-prev">E (${targets.E})</th>`;
    for (let d = 0; d < daysInMonth; d++) {
      const ds = lastEval.dailyStats[d];
      const bad = ds.E !== targets.E;
      const leadCls = ds.leadersE < 1 ? 'zero' : '';
      const colSelCls = selectedCols.has(d) ? 'col-selected' : '';
      html += `<th class="${bad ? 'cnt-bad' : 'cnt-ok'} ${colSelCls}" data-col-d="${d}" title="小夜 ${ds.E} 人｜Leader ${ds.leadersE} 人">${ds.E}<span class="leader-badge ${leadCls}">★${ds.leadersE}</span></th>`;
    }
    html += '</tr>';

    // Row 5: N 統計
    html += `<tr class="row-cnt-n"><th class="col-prev">N (${targets.N})</th>`;
    for (let d = 0; d < daysInMonth; d++) {
      const ds = lastEval.dailyStats[d];
      const bad = ds.N !== targets.N;
      const leadCls = ds.leadersN < 1 ? 'zero' : '';
      const colSelCls = selectedCols.has(d) ? 'col-selected' : '';
      html += `<th class="${bad ? 'cnt-bad' : 'cnt-ok'} ${colSelCls}" data-col-d="${d}" title="大夜 ${ds.N} 人｜Leader ${ds.leadersN} 人">${ds.N}<span class="leader-badge ${leadCls}">★${ds.leadersN}</span></th>`;
    }
    html += '</tr>';

    // Row 6: C8 統計與建議
    html += '<tr class="row-cnt-c8"><th class="col-prev">C8</th>';
    for (let d = 0; d < daysInMonth; d++) {
      const ds = lastEval.dailyStats[d];
      const colSelCls = selectedCols.has(d) ? 'col-selected' : '';
      if (ds.suggestC8 && ds.C8 === 0) {
        html += `<th class="c8-hint ${colSelCls}" data-col-d="${d}" title="當日 A 或 E 不足 13 人，可考慮由另一班調派 C8 支援">可C8</th>`;
      } else {
        html += `<th class="${colSelCls}" data-col-d="${d}">${ds.C8 || 0}</th>`;
      }
    }
    html += '</tr>';

    // Row 7: 備註列
    html += '<tr class="row-note"><th class="col-id"></th><th class="col-name">備註</th><th class="col-prev">月底班</th>';
    for (let d = 0; d < daysInMonth; d++) {
      const note = (dayNotes && dayNotes[String(d + 1)]) || '';
      const shortNote = note.length > 3 ? note.slice(0, 3) : note;
      const colSelCls = selectedCols.has(d) ? 'col-selected' : '';
      html += `<th class="${colSelCls}" data-col-d="${d}" title="${note}">${shortNote}</th>`;
    }
    html += '<th colspan="' + (8 + (showCycles ? lastEval.cal.cycles.length : 0)) + '" style="text-align:left;padding-left:8px;color:#64748b">右方為個人月統計</th>';
    html += '</tr>';

    html += '</thead><tbody>';

    let prevGrp = null;
    for (let i = 0; i < staff.length; i++) {
      const p = staff[i];
      if (groupFilter !== 'ALL' && p.group !== groupFilter) continue;

      const st = lastEval.staffStats[i];
      const dividerCls = (prevGrp !== null && prevGrp !== p.group) ? 'group-divider' : '';
      prevGrp = p.group;

      const nameCls = p.isLeader ? 'name-leader' : ('name-group-' + p.group);
      const tag = p.isAdmin ? '<span class="name-tag">行政</span>' : (p.isTrainee ? '<span class="name-tag">跟班</span>' : '');
      const activeStart = p.activeStartDay || 1;
      const activeEnd = p.activeEndDay || daysInMonth;

      const rowSelCls = selectedRows.has(i) ? 'row-selected' : '';
      html += `<tr class="${dividerCls} ${rowSelCls}" data-staff="${i}">`;
      html += `<td class="col-id ${selectedRows.has(i) ? 'row-selected-head' : ''}" data-sel-row="${i}" title="點擊選取整列檢視（Ctrl 複選、Shift 連選）">${p.id || ''}</td>`;
      html += `<td class="col-name ${nameCls}" data-edit-staff="${i}" title="組別：${p.group}組｜${p.isLeader ? '黃底 Leader' : '一般同仁'}｜點擊編輯屬性">${p.name}${tag}</td>`;
      html += `<td class="col-prev" title="上月底班別：${p.prevEnd || '無'}">${p.prevEnd || ''}</td>`;

      const lockedGrid = ensureLockedGrid();
      for (let d = 0; d < daysInMonth; d++) {
        const val = R.normalizeShift((grid[i] && grid[i][d]) || '');
        const inactive = (d + 1 < activeStart || d + 1 > activeEnd);
        const isLocked = !!(lockedGrid[i] && lockedGrid[i][d]);
        const cIssues = st.cellIssues[d] || [];
        const hasErr = cIssues.some(x => x.severity === 'error');
        const hasCross = cIssues.some(x => x.severity === 'info');
        const isSel = selectedCell && selectedCell.staffIdx === i && selectedCell.dayIdx === d;
        const inRange = selectedRange &&
          i >= Math.min(selectedRange.s1, selectedRange.s2) &&
          i <= Math.max(selectedRange.s1, selectedRange.s2) &&
          d >= Math.min(selectedRange.d1, selectedRange.d2) &&
          d <= Math.max(selectedRange.d1, selectedRange.d2);

        const cls = [
          'day-cell',
          inactive ? 'day-inactive' : shiftClassName(val),
          isLocked ? 'cell-locked' : '',
          hasErr ? 'cell-err' : '',
          hasCross ? 'cell-cross' : '',
          isSel ? 'selected' : '',
          inRange ? 'cell-in-range' : '',
          selectedCols.has(d) ? 'col-selected' : ''
        ].filter(Boolean).join(' ');

        const tooltipParts = [`${p.name} ${month}/${d + 1}：${R.SHIFT_LABELS[val] || val}`];
        if (isLocked) tooltipParts.push('🔒 已鎖定（自動試排與一般筆刷不會更動）');
        for (const ci of cIssues) tooltipParts.push('• ' + ci.msg);

        html += `<td class="${cls}" id="cell_${i}_${d}" data-s="${i}" data-d="${d}" title="${tooltipParts.join('\n')}">${val}</td>`;
      }

      html += `<td class="col-next">${p.nextShift || ''}</td>`;

      const offCls = st.isShortOff ? 'off-err' : (st.isOverOff ? 'off-over' : (st.offTotal < lastEval.baseOffTarget ? 'off-low' : ''));
      const offTip = st.hasLongLeave
        ? `含5天以上長假，建議休 ${st.minOffGoal}~${st.maxOffGoal} 天`
        : `一般人員建議休 ${st.minOffGoal}~${st.maxOffGoal} 天`;
      html += `<td class="col-stat ${offCls}" title="${offTip}">${st.offTotal}${st.hasLongLeave ? '*' : ''}</td>`;
      html += `<td class="col-stat">${st.holidayOff}</td>`;
      html += `<td class="col-stat">${st.r1Count}</td>`;
      html += `<td class="col-stat">${st.oCount}</td>`;
      html += `<td class="col-stat">${st.aCount}</td>`;
      html += `<td class="col-stat ${p.group === 'E' && st.isShortEN ? 'en-warn' : ''}">${st.eCount}</td>`;
      html += `<td class="col-stat ${p.group === 'N' && st.isShortEN ? 'en-warn' : ''}">${st.nCount}</td>`;

      if (showCycles) {
        for (const cs of st.cycleStats) {
          const cCls = cs.violated ? 'cyc-err' : (cs.maybeShort ? 'cyc-warn' : '');
          html += `<td class="col-cycle ${cCls}" title="${cs.label}（已知 ${cs.knownDays} 天中休 ${cs.offDays} 天）">${cs.offDays}/8</td>`;
        }
      }

      html += '</tr>';
    }

    html += '</tbody></table>';
    document.getElementById('gridPane').innerHTML = html;
  }

  // 即時更新整列／整欄選取高亮（不重繪整張表，捲動位置不跳動）
  function applyRowColHighlights() {
    const pane = document.getElementById('gridPane');
    if (!pane) return;
    pane.querySelectorAll('tbody tr[data-staff]').forEach(tr => {
      const s = parseInt(tr.getAttribute('data-staff'), 10);
      const isSel = selectedRows.has(s);
      tr.classList.toggle('row-selected', isSel);
      const idTd = tr.querySelector('td.col-id[data-sel-row]');
      if (idTd) idTd.classList.toggle('row-selected-head', isSel);
    });
    pane.querySelectorAll('th[data-sel-col]').forEach(th => {
      const d = parseInt(th.getAttribute('data-sel-col'), 10);
      th.classList.toggle('col-selected-head', selectedCols.has(d));
    });
    pane.querySelectorAll('th[data-col-d]').forEach(th => {
      const d = parseInt(th.getAttribute('data-col-d'), 10);
      th.classList.toggle('col-selected', selectedCols.has(d));
    });
    pane.querySelectorAll('td.day-cell[data-d]').forEach(td => {
      const d = parseInt(td.getAttribute('data-d'), 10);
      td.classList.toggle('col-selected', selectedCols.has(d));
    });
  }

  function renderSidePanel() {
    const body = document.getElementById('sideBody');
    const issues = lastEval.issues;

    document.getElementById('tabAll').textContent = `全部 (${issues.length})`;
    document.getElementById('tabErr').textContent = `🔴 紅燈 (${lastEval.summary.errorCount})`;
    document.getElementById('tabWarn').textContent = `🟡 黃燈 (${lastEval.summary.warnCount})`;

    if (activeSideTab === 'info') {
      const cyclesHtml = lastEval.cal.cycles.map(c =>
        `<div style="padding:6px 8px;background:#f8fafc;border-radius:6px;margin-bottom:6px;border:1px solid #e2e8f0">
          <strong>${c.label}</strong><br>
          <span style="color:#64748b;font-size:11.5px">${c.endsInOrBeforeMonth ? '本月內結束（需合計滿 8 天休假）' : '跨至下月進行中'}</span>
        </div>`
      ).join('');
      const weeksHtml = lastEval.cal.weeks.map(w =>
        `<span style="display:inline-block;padding:2px 7px;margin:2px;background:#eff6ff;border-radius:4px;font-size:11.5px">${w.label}</span>`
      ).join('');
      body.innerHTML = `
        <div style="font-weight:700;margin-bottom:6px">📅 本月四週週期區間</div>
        ${cyclesHtml}
        <div style="font-weight:700;margin:10px 0 6px">📆 本月自然週（週一～週日）</div>
        <div style="margin-bottom:12px">${weeksHtml}</div>
        <div style="font-weight:700;margin:10px 0 6px">⌨️ 鍵盤快速鍵（點選格子後直接按）</div>
        <div style="font-size:12px;color:#475569;line-height:1.7;background:#f8fafc;padding:8px 10px;border-radius:6px;border:1px solid #e2e8f0">
          <b>滑鼠拖曳框選</b>：選好筆刷後拖曳可直接批次套用；或先在「選取」模式框選再點筆刷／按鍵盤<br>
          <b>🔒 鎖定筆刷 / L 鍵</b>：鎖定或解鎖格子（自動試排與一般筆刷不會改動已鎖定格）<br>
          <b>點左側編號</b>：選取整橫列（Ctrl 複選、Shift 連選）<br>
          <b>點上方日期</b>：選取整直欄（點「星期」切換假日）<br>
          <b>Esc 或點「編號」標題</b>：清除框選／整列／整欄選取<br>
          <b>A / E / N</b>：白班 / 小夜 / 大夜<br>
          <b>O</b>：休假 ｜ <b>R</b>：預休 R1<br>
          <b>C</b>：支援班 C8 ｜ <b>8</b>：公假 O8<br>
          <b>. (句點)</b>：行政/跟班 A. ｜ <b>Delete</b>：清空<br>
          <b>方向鍵 ↑↓←→</b>：像 Excel 一樣移動格子
        </div>
      `;
      return;
    }

    const filtered = issues.filter(x => activeSideTab === 'all' || x.severity === activeSideTab);
    if (filtered.length === 0) {
      body.innerHTML = `<div class="empty-state">🎉 太棒了！目前沒有任何${activeSideTab === 'error' ? '紅燈違規' : (activeSideTab === 'warn' ? '黃燈提醒' : '問題')}！</div>`;
      return;
    }

    const manualBanner = (lastEval.summary.errorCount > 0 && (activeSideTab === 'all' || activeSideTab === 'error'))
      ? `<div style="background:#fef2f2;border:1px solid #fecaca;border-radius:8px;padding:8px 10px;margin-bottom:8px;color:#991b1b;font-size:12px;line-height:1.5">
          <b>⚠️ 有 ${lastEval.summary.errorCount} 處無法自動解開，請人工編排</b><br>
          以下紅燈項目受限於預休、連上或 Leader 人數限制，請點擊卡片定位後直接手動微調。
        </div>`
      : '';

    body.innerHTML = manualBanner + filtered.map(iss => `
      <div class="issue-card ${iss.severity}" data-jump-s="${iss.staffIdx}" data-jump-d="${iss.dayIdx}">
        <div class="issue-card-top">
          <span class="issue-cat">${iss.category}</span>
          ${iss.severity === 'error' ? '<span style="font-size:10.5px;font-weight:700;color:#dc2626">👉 請人工編排</span>' : ''}
        </div>
        <div class="issue-title">${iss.title}</div>
        <div class="issue-detail">${iss.detail}</div>
      </div>
    `).join('');
  }

  function applyBrushToCells(cells, brushVal) {
    if (!appState || !cells || cells.length === 0) return;
    const lg = ensureLockedGrid();

    if (brushVal === '__LOCK__') {
      const allLocked = cells.every(c => !!(lg[c.staffIdx] && lg[c.staffIdx][c.dayIdx]));
      const targetState = !allLocked;
      pushUndo();
      for (const c of cells) {
        lg[c.staffIdx][c.dayIdx] = targetState;
      }
      saveLocal();
      renderAll();
      if (cells.length > 1) {
        showToast(targetState ? `🔒 已鎖定 ${cells.length} 格` : `🔓 已解除鎖定 ${cells.length} 格`, 2400);
      } else {
        showToast(targetState ? '🔒 已鎖定此格（自動試排不會更動）' : '🔓 已解除鎖定', 1800);
      }
      return;
    }

    let changed = 0;
    let skippedLocked = 0;
    const toUpdate = [];
    for (const c of cells) {
      if (lg[c.staffIdx] && lg[c.staffIdx][c.dayIdx]) {
        skippedLocked++;
        continue;
      }
      const oldCode = appState.grid[c.staffIdx][c.dayIdx] || '';
      if (oldCode !== brushVal) {
        toUpdate.push(c);
        changed++;
      }
    }

    if (changed > 0) {
      pushUndo();
      for (const c of toUpdate) {
        appState.grid[c.staffIdx][c.dayIdx] = brushVal;
      }
      saveLocal();
      renderAll();
    }

    if (cells.length > 1) {
      const label = brushVal === '' ? '空白' : brushVal;
      if (changed > 0) {
        showToast(
          skippedLocked > 0
            ? `已批次填入「${label}」至 ${changed} 格（已略過 ${skippedLocked} 個鎖定格）`
            : `已批次填入「${label}」至 ${changed} 格`,
          2600
        );
      } else if (skippedLocked > 0) {
        showToast(`🔒 框選的 ${skippedLocked} 格皆已鎖定，請先用「🔒 鎖定」解除`, 2600);
      }
    } else if (skippedLocked > 0) {
      showToast('🔒 此格已鎖定，請先用「🔒 鎖定」筆刷或按 L 鍵解鎖', 2400);
    }
  }

  function setCellShift(staffIdx, dayIdx, newCode) {
    applyBrushToCells([{ staffIdx, dayIdx }], newCode);
  }

  function cycleCellShift(staffIdx, dayIdx) {
    if (isCellLocked(staffIdx, dayIdx)) {
      showToast('🔒 此格已鎖定，請先用「🔒 鎖定」筆刷或按 L 鍵解鎖', 2400);
      return;
    }
    const p = appState.staff[staffIdx];
    const cur = appState.grid[staffIdx][dayIdx] || '';
    const primary = p.isTrainee ? 'A.' : p.group;
    const seq = [primary, 'O', 'R1', 'A', 'E', 'N', 'C8', 'O8', 'A.'];
    // 去重保留順序
    const uniq = [];
    for (const s of seq) if (!uniq.includes(s)) uniq.push(s);
    const idx = uniq.indexOf(cur);
    const next = uniq[(idx + 1) % uniq.length];
    setCellShift(staffIdx, dayIdx, next);
  }

  function jumpToCell(staffIdx, dayIdx) {
    if (groupFilter !== 'ALL' && staffIdx >= 0 && appState.staff[staffIdx].group !== groupFilter) {
      groupFilter = 'ALL';
      document.getElementById('groupFilter').value = 'ALL';
      renderAll();
    }
    const sIdx = staffIdx >= 0 ? staffIdx : 0;
    const dIdx = dayIdx >= 0 ? dayIdx : 0;
    selectedCell = { staffIdx: sIdx, dayIdx: dIdx };
    renderAll();
    const cell = document.getElementById(`cell_${sIdx}_${dIdx}`);
    if (cell) {
      cell.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'center' });
      cell.classList.remove('flash');
      void cell.offsetWidth;
      cell.classList.add('flash');
    }
  }

  // 開啟人員屬性編輯視窗
  function openStaffModal(idx) {
    editingStaffIdx = idx;
    const p = appState.staff[idx];
    document.getElementById('mStaffName').textContent = `編輯人員設定：${p.name}`;
    document.getElementById('fStaffId').value = p.id || '';
    document.getElementById('fStaffGroup').value = p.group || 'A';
    document.getElementById('fStaffPrev').value = p.prevEnd || '';
    document.getElementById('fStaffNext').value = p.nextShift || '';
    document.getElementById('fStaffLeader').checked = !!p.isLeader;
    document.getElementById('fStaffAdmin').checked = !!p.isAdmin;
    document.getElementById('fStaffTrainee').checked = !!p.isTrainee;
    document.getElementById('fStaffTrainUntil').value = p.traineeUntilDay || 0;
    document.getElementById('fStaffStart').value = p.activeStartDay || 1;
    document.getElementById('fStaffEnd').value = p.activeEndDay || lastEval.cal.daysInMonth;
    document.getElementById('staffModal').classList.add('open');
  }

  function saveStaffModal() {
    if (editingStaffIdx < 0) return;
    const p = appState.staff[editingStaffIdx];
    p.id = document.getElementById('fStaffId').value.trim();
    p.group = document.getElementById('fStaffGroup').value;
    p.prevEnd = document.getElementById('fStaffPrev').value.trim();
    p.nextShift = document.getElementById('fStaffNext').value;
    p.isLeader = document.getElementById('fStaffLeader').checked;
    p.isAdmin = document.getElementById('fStaffAdmin').checked;
    p.isTrainee = document.getElementById('fStaffTrainee').checked;
    p.traineeUntilDay = Math.max(0, Math.min(lastEval.cal.daysInMonth, parseInt(document.getElementById('fStaffTrainUntil').value, 10) || 0));
    p.activeStartDay = Math.max(1, parseInt(document.getElementById('fStaffStart').value, 10) || 1);
    p.activeEndDay = Math.min(lastEval.cal.daysInMonth, parseInt(document.getElementById('fStaffEnd').value, 10) || lastEval.cal.daysInMonth);

    document.getElementById('staffModal').classList.remove('open');
    saveLocal();
    renderAll();
    showToast(`已更新 ${p.name} 的設定`);
  }

  // 快速批次設定行政/新人跟班(A.)視窗
  function openRolesModal() {
    if (!appState) return;
    const days = lastEval.cal.daysInMonth;
    const rowsHtml = appState.staff
      .map((p, idx) => ({ p, idx }))
      .filter(x => x.p.group === 'A')
      .map(({ p, idx }) => `
        <tr style="border-bottom:1px solid #e2e8f0">
          <td style="padding:5px 8px;font-weight:600">${p.name}</td>
          <td style="padding:5px 6px;color:#64748b;text-align:center">${p.prevEnd || '-'}</td>
          <td style="padding:5px 6px;text-align:center"><input type="checkbox" data-role-admin="${idx}" ${p.isAdmin ? 'checked' : ''}></td>
          <td style="padding:5px 6px;text-align:center"><input type="checkbox" data-role-train="${idx}" ${p.isTrainee ? 'checked' : ''}></td>
          <td style="padding:5px 6px;text-align:center"><input type="number" data-role-until="${idx}" value="${p.traineeUntilDay || 0}" min="0" max="${days}" style="width:52px;padding:2px 4px;text-align:center"></td>
          <td style="padding:5px 6px;text-align:center"><input type="number" data-role-end="${idx}" value="${p.activeEndDay || days}" min="1" max="${days}" style="width:52px;padding:2px 4px;text-align:center"></td>
        </tr>
      `).join('');

    document.getElementById('rolesTableWrap').innerHTML = `
      <table style="width:100%;border-collapse:collapse;font-size:12.5px">
        <thead style="background:#f8fafc;position:sticky;top:0">
          <tr style="border-bottom:1px solid #cbd5e1">
            <th style="padding:6px 8px;text-align:left">A組姓名</th>
            <th style="padding:6px 6px">月底班</th>
            <th style="padding:6px 6px">行政班</th>
            <th style="padding:6px 6px">全月跟班(A.)</th>
            <th style="padding:6px 6px">跟班至幾號</th>
            <th style="padding:6px 6px">在職至幾號</th>
          </tr>
        </thead>
        <tbody>${rowsHtml}</tbody>
      </table>
    `;
    document.getElementById('rolesModal').classList.add('open');
  }

  function saveRolesModal() {
    const days = lastEval.cal.daysInMonth;
    document.querySelectorAll('[data-role-admin]').forEach(el => {
      const idx = parseInt(el.getAttribute('data-role-admin'), 10);
      appState.staff[idx].isAdmin = el.checked;
    });
    document.querySelectorAll('[data-role-train]').forEach(el => {
      const idx = parseInt(el.getAttribute('data-role-train'), 10);
      appState.staff[idx].isTrainee = el.checked;
    });
    document.querySelectorAll('[data-role-until]').forEach(el => {
      const idx = parseInt(el.getAttribute('data-role-until'), 10);
      appState.staff[idx].traineeUntilDay = Math.max(0, Math.min(days, parseInt(el.value, 10) || 0));
    });
    document.querySelectorAll('[data-role-end]').forEach(el => {
      const idx = parseInt(el.getAttribute('data-role-end'), 10);
      appState.staff[idx].activeEndDay = Math.max(1, Math.min(days, parseInt(el.value, 10) || days));
    });
    document.getElementById('rolesModal').classList.remove('open');
    saveLocal();
    renderAll();
    showToast('已更新行政／跟班人員名單，現在可點擊「⚡ 一鍵自動試排」');
  }

  // 開啟系統參數設定視窗
  function openSettingsModal() {
    document.getElementById('fSetYear').value = appState.year;
    document.getElementById('fSetMonth').value = appState.month;
    document.getElementById('fSetAnchor').value = appState.cycleAnchorDate || '2026-12-28';
    document.getElementById('fSetTargetA').value = (appState.dailyTargets && appState.dailyTargets.A) || 13;
    document.getElementById('fSetTargetE').value = (appState.dailyTargets && appState.dailyTargets.E) || 13;
    document.getElementById('fSetTargetN').value = (appState.dailyTargets && appState.dailyTargets.N) || 8;
    document.getElementById('fSetCross').checked = appState.allowCrossGroup !== false;
    document.getElementById('settingsModal').classList.add('open');
  }

  function saveSettingsModal() {
    appState.year = parseInt(document.getElementById('fSetYear').value, 10) || appState.year;
    appState.rocYear = appState.year - 1911;
    appState.month = parseInt(document.getElementById('fSetMonth').value, 10) || appState.month;
    appState.cycleAnchorDate = document.getElementById('fSetAnchor').value || '2026-12-28';
    appState.dailyTargets = {
      A: parseInt(document.getElementById('fSetTargetA').value, 10) || 13,
      E: parseInt(document.getElementById('fSetTargetE').value, 10) || 13,
      N: parseInt(document.getElementById('fSetTargetN').value, 10) || 8
    };
    appState.allowCrossGroup = document.getElementById('fSetCross').checked;
    document.getElementById('settingsModal').classList.remove('open');
    saveLocal();
    renderAll();
    showToast('已套用系統排班參數');
  }

  function bindEvents() {
    // 匯入 Excel
    document.getElementById('btnImport').addEventListener('click', () => {
      document.getElementById('fileInput').value = '';
      document.getElementById('fileInput').click();
    });
    document.getElementById('fileInput').addEventListener('change', async (e) => {
      const file = e.target.files[0];
      if (!file) return;
      await handleImportFile(file);
    });

    // 清空回到空白起始頁
    document.getElementById('btnClear').addEventListener('click', () => {
      appState = null;
      lastEval = null;
      undoStack = [];
      selectedCell = null;
      renderEmptyState();
      showToast('已清空畫面，可重新匯入預班表');
    });

    // 一鍵自動試排
    document.getElementById('btnAuto').addEventListener('click', () => {
      if (!appState) return;
      pushUndo();
      const t0 = performance.now();
      const res = window.NurseScheduler.autoSchedule(appState, {
        attempts: 10,
        allowCrossGroup: appState.allowCrossGroup !== false
      });
      const ms = Math.round(performance.now() - t0);
      appState.grid = res.grid;
      saveLocal();
      renderAll();
      const s = res.evaluation.summary;
      if (s.errorCount > 0) {
        showToast(`試排完成 (${ms}ms)｜尚有 ${s.errorCount} 處紅燈無法自動解開，請依右側「請人工編排」手動微調`, 5200);
      } else {
        showToast(`試排完成 (${ms}ms)｜🎉 紅燈 0 筆・黃燈 ${s.warnCount} 筆・人力全數達標！`, 4200);
      }
    });

    // 行政/跟班批次設定
    document.getElementById('btnRoles').addEventListener('click', openRolesModal);
    document.getElementById('btnSaveRoles').addEventListener('click', saveRolesModal);
    document.getElementById('btnCloseRoles').addEventListener('click', () => {
      document.getElementById('rolesModal').classList.remove('open');
    });

    // 復原
    document.getElementById('btnUndo').addEventListener('click', () => {
      if (!undoStack.length) return;
      const snap = JSON.parse(undoStack.pop());
      if (Array.isArray(snap)) {
        appState.grid = snap;
      } else {
        appState.grid = snap.grid;
        if (snap.lockedGrid) appState.lockedGrid = snap.lockedGrid;
      }
      saveLocal();
      renderAll();
      showToast('已復原上一步');
    });

    // 匯出 Excel
    document.getElementById('btnExport').addEventListener('click', async () => {
      if (!appState) return;
      try {
        const fname = await window.NurseExcelIO.exportExcelFile(appState);
        showToast(`已匯出標準班表：${fname}`, 3600);
      } catch (err) {
        alert('匯出失敗：' + err.message);
      }
    });

    // 設定
    document.getElementById('btnSettings').addEventListener('click', openSettingsModal);
    document.getElementById('btnSaveSettings').addEventListener('click', saveSettingsModal);
    document.getElementById('btnCloseSettings').addEventListener('click', () => {
      document.getElementById('settingsModal').classList.remove('open');
    });

    // 人員設定 Modal
    document.getElementById('btnSaveStaff').addEventListener('click', saveStaffModal);
    document.getElementById('btnCloseStaff').addEventListener('click', () => {
      document.getElementById('staffModal').classList.remove('open');
    });

    // 刷筆工具（若在「選取」模式下已框選多格，點筆刷會直接批次套用到框選範圍）
    document.querySelectorAll('.brush-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        const val = btn.getAttribute('data-brush');
        if (val !== '__SELECT__' && activeBrush === null && selectedRange && appState) {
          const cells = getRangeCells(selectedRange);
          if (cells.length > 1) {
            applyBrushToCells(cells, val);
            selectedRange = null;
            applyRangeHighlight(null);
            return;
          }
        }
        if (val === '__SELECT__') {
          activeBrush = null;
        } else {
          activeBrush = val;
          selectedRange = null;
          applyRangeHighlight(null);
        }
        document.querySelectorAll('.brush-btn').forEach(b => b.classList.remove('active'));
        btn.classList.add('active');
      });
    });

    // 組別篩選與四週週期顯示
    document.getElementById('groupFilter').addEventListener('change', (e) => {
      groupFilter = e.target.value;
      renderTable();
    });
    document.getElementById('chkCycles').addEventListener('change', (e) => {
      showCycles = e.target.checked;
      renderTable();
    });
    document.getElementById('btnToggleSide').addEventListener('click', () => {
      document.getElementById('sidePanel').classList.toggle('collapsed');
    });

    // 表格點擊委派
    document.getElementById('gridPane').addEventListener('click', (e) => {
      const holTh = e.target.closest('[data-toggle-hol]');
      if (holTh) {
        const dayNum = parseInt(holTh.getAttribute('data-toggle-hol'), 10);
        const idx = appState.holidays.indexOf(dayNum);
        if (idx >= 0) appState.holidays.splice(idx, 1);
        else appState.holidays.push(dayNum);
        appState.holidays.sort((a, b) => a - b);
        saveLocal();
        renderAll();
        showToast(`${appState.month}/${dayNum} 已切換為「${idx >= 0 ? '非假日' : '假日'}」（本月應休 ${appState.holidays.length} 天）`);
        return;
      }

      // 清除整列／整欄／框選（點擊左上角「編號」）
      if (e.target.closest('[data-clear-sel]')) {
        selectedRows.clear();
        selectedCols.clear();
        selectedRange = null;
        lastSelectedRow = null;
        lastSelectedCol = null;
        applyRowColHighlights();
        applyRangeHighlight(null);
        return;
      }

      // 點擊日期標題：選取整欄（像 Excel 欄標，支援 Ctrl 複選、Shift 連選）
      const selColTh = e.target.closest('[data-sel-col]');
      if (selColTh) {
        const d = parseInt(selColTh.getAttribute('data-sel-col'), 10);
        if (e.shiftKey && lastSelectedCol !== null) {
          const lo = Math.min(lastSelectedCol, d);
          const hi = Math.max(lastSelectedCol, d);
          if (!e.ctrlKey && !e.metaKey) selectedCols.clear();
          for (let k = lo; k <= hi; k++) selectedCols.add(k);
        } else if (e.ctrlKey || e.metaKey) {
          if (selectedCols.has(d)) selectedCols.delete(d);
          else selectedCols.add(d);
          lastSelectedCol = d;
        } else {
          if (selectedCols.size === 1 && selectedCols.has(d)) {
            selectedCols.clear();
            lastSelectedCol = null;
          } else {
            selectedCols.clear();
            selectedCols.add(d);
            lastSelectedCol = d;
          }
        }
        applyRowColHighlights();
        return;
      }

      // 點擊左側編號：選取整列（像 Excel 列號，支援 Ctrl 複選、Shift 連選）
      const selRowTd = e.target.closest('[data-sel-row]');
      if (selRowTd) {
        const s = parseInt(selRowTd.getAttribute('data-sel-row'), 10);
        if (e.shiftKey && lastSelectedRow !== null) {
          const lo = Math.min(lastSelectedRow, s);
          const hi = Math.max(lastSelectedRow, s);
          if (!e.ctrlKey && !e.metaKey) selectedRows.clear();
          for (let k = lo; k <= hi; k++) selectedRows.add(k);
        } else if (e.ctrlKey || e.metaKey) {
          if (selectedRows.has(s)) selectedRows.delete(s);
          else selectedRows.add(s);
          lastSelectedRow = s;
        } else {
          if (selectedRows.size === 1 && selectedRows.has(s)) {
            selectedRows.clear();
            lastSelectedRow = null;
          } else {
            selectedRows.clear();
            selectedRows.add(s);
            lastSelectedRow = s;
          }
        }
        applyRowColHighlights();
        return;
      }

      const staffTd = e.target.closest('[data-edit-staff]');
      if (staffTd) {
        openStaffModal(parseInt(staffTd.getAttribute('data-edit-staff'), 10));
        return;
      }

      const cell = e.target.closest('.day-cell');
      if (cell) {
        if (suppressNextCellClick) return;
        const s = parseInt(cell.getAttribute('data-s'), 10);
        const d = parseInt(cell.getAttribute('data-d'), 10);
        selectedCell = { staffIdx: s, dayIdx: d };
        selectedRange = null;
        if (activeBrush !== null) {
          applyBrushToCells([{ staffIdx: s, dayIdx: d }], activeBrush);
        } else {
          renderTable();
        }
      }
    });

    // 滑鼠拖曳框選（筆刷模式放開即批次套用；選取模式放開保留框選，可再點筆刷或按鍵盤批次套用）
    const gridPaneEl = document.getElementById('gridPane');
    gridPaneEl.addEventListener('mousedown', (e) => {
      if (e.button !== 0 || !appState) return;
      const cell = e.target.closest('.day-cell');
      if (!cell) return;
      e.preventDefault();
      const s = parseInt(cell.getAttribute('data-s'), 10);
      const d = parseInt(cell.getAttribute('data-d'), 10);
      isDraggingCells = true;
      dragStart = { staffIdx: s, dayIdx: d };
      dragEnd = { staffIdx: s, dayIdx: d };
      selectedCell = { staffIdx: s, dayIdx: d };
      applyRangeHighlight({ s1: s, s2: s, d1: d, d2: d });
    });

    gridPaneEl.addEventListener('mouseover', (e) => {
      if (!isDraggingCells) return;
      const cell = e.target.closest('.day-cell');
      if (!cell) return;
      const s = parseInt(cell.getAttribute('data-s'), 10);
      const d = parseInt(cell.getAttribute('data-d'), 10);
      if (dragEnd && dragEnd.staffIdx === s && dragEnd.dayIdx === d) return;
      dragEnd = { staffIdx: s, dayIdx: d };
      applyRangeHighlight({ s1: dragStart.staffIdx, s2: s, d1: dragStart.dayIdx, d2: d });
    });

    document.addEventListener('mouseup', () => {
      if (!isDraggingCells) return;
      isDraggingCells = false;
      suppressNextCellClick = true;
      setTimeout(() => { suppressNextCellClick = false; }, 0);

      const r = { s1: dragStart.staffIdx, s2: dragEnd.staffIdx, d1: dragStart.dayIdx, d2: dragEnd.dayIdx };
      const cells = getRangeCells(r);

      if (activeBrush !== null) {
        selectedRange = null;
        selectedCell = { staffIdx: dragEnd.staffIdx, dayIdx: dragEnd.dayIdx };
        applyRangeHighlight(null);
        applyBrushToCells(cells, activeBrush);
      } else {
        selectedCell = { staffIdx: dragStart.staffIdx, dayIdx: dragStart.dayIdx };
        selectedRange = cells.length > 1 ? r : null;
        renderTable();
      }
    });

    // 雙擊格子快速循環切換班別
    document.getElementById('gridPane').addEventListener('dblclick', (e) => {
      const cell = e.target.closest('.day-cell');
      if (!cell) return;
      const s = parseInt(cell.getAttribute('data-s'), 10);
      const d = parseInt(cell.getAttribute('data-d'), 10);
      selectedCell = { staffIdx: s, dayIdx: d };
      cycleCellShift(s, d);
    });

    // 右側提醒面板切換與點擊定位
    document.querySelectorAll('.side-tab').forEach(tab => {
      tab.addEventListener('click', () => {
        activeSideTab = tab.getAttribute('data-tab');
        document.querySelectorAll('.side-tab').forEach(t => t.classList.remove('active'));
        tab.classList.add('active');
        renderSidePanel();
      });
    });

    document.getElementById('sideBody').addEventListener('click', (e) => {
      const card = e.target.closest('.issue-card');
      if (!card) return;
      const s = parseInt(card.getAttribute('data-jump-s'), 10);
      const d = parseInt(card.getAttribute('data-jump-d'), 10);
      jumpToCell(s, d);
    });

    // 鍵盤快速輸入與方向鍵移動
    document.addEventListener('keydown', (e) => {
      if (document.querySelector('.modal-backdrop.open')) return;
      if (e.target.tagName === 'INPUT' || e.target.tagName === 'SELECT') return;
      if (e.key === 'Escape' && (selectedRows.size > 0 || selectedCols.size > 0 || selectedRange)) {
        selectedRows.clear();
        selectedCols.clear();
        selectedRange = null;
        lastSelectedRow = null;
        lastSelectedCol = null;
        applyRowColHighlights();
        applyRangeHighlight(null);
        return;
      }
      if ((!selectedCell && !selectedRange) || !appState) return;

      const { staffIdx, dayIdx } = selectedCell || { staffIdx: selectedRange.s1, dayIdx: selectedRange.d1 };
      const days = lastEval.cal.daysInMonth;
      const key = e.key.toUpperCase();
      const targetCells = selectedRange ? getRangeCells(selectedRange) : [{ staffIdx, dayIdx }];

      if (e.key === 'ArrowRight') {
        e.preventDefault();
        selectedRange = null;
        selectedCell = { staffIdx, dayIdx: Math.min(days - 1, dayIdx + 1) };
        renderTable();
      } else if (e.key === 'ArrowLeft') {
        e.preventDefault();
        selectedRange = null;
        selectedCell = { staffIdx, dayIdx: Math.max(0, dayIdx - 1) };
        renderTable();
      } else if (e.key === 'ArrowDown') {
        e.preventDefault();
        selectedRange = null;
        selectedCell = { staffIdx: Math.min(appState.staff.length - 1, staffIdx + 1), dayIdx };
        renderTable();
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        selectedRange = null;
        selectedCell = { staffIdx: Math.max(0, staffIdx - 1), dayIdx };
        renderTable();
      } else if (key === 'A') { applyBrushToCells(targetCells, 'A'); }
      else if (key === 'E') { applyBrushToCells(targetCells, 'E'); }
      else if (key === 'N') { applyBrushToCells(targetCells, 'N'); }
      else if (key === 'O') { applyBrushToCells(targetCells, 'O'); }
      else if (key === 'R') { applyBrushToCells(targetCells, 'R1'); }
      else if (key === 'C') { applyBrushToCells(targetCells, 'C8'); }
      else if (key === '8') { applyBrushToCells(targetCells, 'O8'); }
      else if (e.key === '.') { applyBrushToCells(targetCells, 'A.'); }
      else if (key === 'L') { applyBrushToCells(targetCells, '__LOCK__'); }
      else if (e.key === 'Delete' || e.key === 'Backspace') { applyBrushToCells(targetCells, ''); }
      else if ((e.ctrlKey || e.metaKey) && key === 'Z') {
        e.preventDefault();
        document.getElementById('btnUndo').click();
      }
    });
  }

  function init() {
    bindEvents();
    // 一開始維持空白頁，等待匯入當月預班表後才顯示
    renderEmptyState();
  }

  window.addEventListener('DOMContentLoaded', init);
})();
