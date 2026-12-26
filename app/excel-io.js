// Excel 匯入（預班表 / 既有班表）與標準格式匯出（使用離線 ExcelJS）
(function (global) {
  'use strict';

  function colNumToLetter(num) {
    let s = '';
    let n = num;
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function getCellText(cell) {
    if (!cell) return '';
    const target = (cell.isMerged && cell.master) ? cell.master : cell;
    if (target.value === null || target.value === undefined) return '';
    const v = target.value;
    if (typeof v === 'string') return v.trim();
    if (typeof v === 'number') return String(v);
    if (v instanceof Date) {
      return (v.getUTCMonth() + 1) + '/' + v.getUTCDate();
    }
    if (typeof v === 'object') {
      if (v.richText) return v.richText.map(r => r.text).join('').trim();
      if (v.result !== undefined && v.result !== null) {
        if (v.result instanceof Date) return (v.result.getUTCMonth() + 1) + '/' + v.result.getUTCDate();
        if (typeof v.result === 'object' && v.result.error) return '';
        return String(v.result).trim();
      }
      if (v.text) return String(v.text).trim();
    }
    return '';
  }

  function getCellFillHex(cell) {
    if (!cell || !cell.fill || !cell.fill.fgColor) return '';
    const argb = cell.fill.fgColor.argb || '';
    return argb.toUpperCase();
  }

  // 匯入 Excel（自動支援「預班表」或「X月班表」格式）
  async function importExcelFile(file, fallbackYear) {
    const ExcelJS = global.ExcelJS;
    if (!ExcelJS) throw new Error('ExcelJS 函式庫未載入');

    // 先從檔名偵測民國年（例如 116年 → 2027）或西元年（2027）
    let fileHintYear = fallbackYear || new Date().getFullYear();
    const rocMatch = file.name.match(/(\d{3})年/);
    const adMatch = file.name.match(/(20\d{2})年?/);
    if (rocMatch) fileHintYear = 1911 + parseInt(rocMatch[1], 10);
    else if (adMatch) fileHintYear = parseInt(adMatch[1], 10);

    const buf = await file.arrayBuffer();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf);

    let ws = wb.worksheets.find(s => s.name.includes('預班')) || wb.worksheets[0];
    const sheetNames = wb.worksheets.map(s => s.name);

    return parseWorksheet(ws, fileHintYear, sheetNames, wb);
  }

  function parseWorksheet(ws, fallbackYear, sheetNames, wb) {
    const R = global.NurseRules;
    // 1. 尋找第 1 列（或前 3 列）的日期起始欄與結束欄
    let dateRowIdx = 1;
    let firstDateCol = -1;
    let lastDateCol = -1;
    let detectedMonth = 1;
    let detectedYear = fallbackYear;

    for (let r = 1; r <= 3; r++) {
      const row = ws.getRow(r);
      let startC = -1, endC = -1;
      for (let c = 1; c <= 45; c++) {
        const cell = row.getCell(c);
        const val = cell.value;
        let isDate = false;
        if (val instanceof Date) {
          isDate = true;
          if (startC === -1) {
            detectedYear = val.getUTCFullYear();
            detectedMonth = val.getUTCMonth() + 1;
          }
        } else {
          const txt = getCellText(cell);
          const m = txt.match(/^(\d{1,2})\/(\d{1,2})$/);
          if (m) {
            isDate = true;
            if (startC === -1) detectedMonth = parseInt(m[1], 10);
          }
        }
        if (isDate) {
          if (startC === -1) startC = c;
          endC = c;
        } else if (startC !== -1 && endC - startC >= 25) {
          break;
        }
      }
      if (startC !== -1 && (endC - startC + 1) >= 28) {
        dateRowIdx = r;
        firstDateCol = startC;
        lastDateCol = endC;
        break;
      }
    }

    if (firstDateCol === -1) {
      throw new Error('找不到日期列（例如 1/1 ~ 1/31），請確認 Excel 格式是否正確。');
    }

    const daysInMonth = lastDateCol - firstDateCol + 1;

    // 依第 2 列星期文字（例如「週五」）校對正確年份，避免 Excel 日期儲存格年份誤植為前一年
    const dowMap = { '日': 0, '一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6 };
    const dowTxt = getCellText(ws.getRow(dateRowIdx + 1).getCell(firstDateCol));
    const dowMatch = dowTxt.match(/[日一二三四五六]/);
    if (dowMatch) {
      const targetDow = dowMap[dowMatch[0]];
      const candidates = [fallbackYear, detectedYear, fallbackYear + 1, fallbackYear - 1, detectedYear + 1, detectedYear - 1, fallbackYear + 2];
      for (const y of candidates) {
        if (y && R.makeDate(y, detectedMonth, 1).getUTCDay() === targetDow) {
          detectedYear = y;
          break;
        }
      }
    } else if (fallbackYear) {
      detectedYear = fallbackYear;
    }

    // 2. 偵測「月底班」、「姓名」、「編號」、「下月班別」所在欄位與資料起始列
    let prevEndCol = firstDateCol - 1;
    let nameCol = 1;
    let idCol = -1;
    let dataStartRow = -1;
    let holidayRowIdx = -1;
    let noteRowIdx = -1;

    for (let r = 1; r <= 12; r++) {
      for (let c = 1; c < firstDateCol; c++) {
        const txt = getCellText(ws.getRow(r).getCell(c));
        if (txt.includes('月底班')) {
          prevEndCol = c;
          noteRowIdx = r;
        }
      }
      const firstDayTxt = getCellText(ws.getRow(r).getCell(firstDateCol));
      if (firstDayTxt === '假日' || firstDayTxt === '非假日') {
        holidayRowIdx = r;
      }
    }

    // 判斷資料起始列（第一個有中文姓名的列，避開標題字樣）
    const headerWordRe = /^(編號|姓名|月底班|合計|總計|班別|白班|小夜|大夜|備註)$/;
    for (let r = dateRowIdx + 2; r <= 15; r++) {
      for (let c = 1; c < prevEndCol; c++) {
        const txt = getCellText(ws.getRow(r).getCell(c));
        if (/^[\u4e00-\u9fa5]{2,4}$/.test(txt) && !headerWordRe.test(txt)) {
          nameCol = c;
          dataStartRow = r;
          if (c >= 2) {
            const leftTxt = getCellText(ws.getRow(r).getCell(c - 1));
            if (/^\d+$/.test(leftTxt)) idCol = c - 1;
          }
          break;
        }
      }
      if (dataStartRow !== -1) break;
    }
    if (dataStartRow === -1) {
      dataStartRow = noteRowIdx !== -1 ? noteRowIdx + 1 : 8;
    }

    // 讀取備註／國定連假列（支援合併儲存格，如 W8:Y8「端午連假」）
    const dayNotes = {};
    const noteRowCandidates = [];
    if (noteRowIdx > dateRowIdx + 1 && noteRowIdx !== holidayRowIdx) noteRowCandidates.push(noteRowIdx);
    const aboveDataRow = dataStartRow - 1;
    if (aboveDataRow > dateRowIdx + 1 && aboveDataRow !== holidayRowIdx && !noteRowCandidates.includes(aboveDataRow)) {
      noteRowCandidates.push(aboveDataRow);
    }
    for (const nr of noteRowCandidates) {
      for (let d = 0; d < daysInMonth; d++) {
        if (dayNotes[String(d + 1)]) continue;
        const txt = getCellText(ws.getRow(nr).getCell(firstDateCol + d));
        if (txt && !/^週[一二三四五六日]$/.test(txt) && !/^\d+$/.test(txt) && txt !== '假日' && txt !== '非假日') {
          dayNotes[String(d + 1)] = txt;
        }
      }
    }

    // 偵測假日（若有假日列直接讀，否則以週六、週日＋國定連假備註為預設假日）
    const holidays = [];
    for (let d = 0; d < daysInMonth; d++) {
      const col = firstDateCol + d;
      if (holidayRowIdx !== -1) {
        const txt = getCellText(ws.getRow(holidayRowIdx).getCell(col));
        if (txt === '假日') holidays.push(d + 1);
      } else {
        const dt = R.makeDate(detectedYear, detectedMonth, d + 1);
        const dow = dt.getUTCDay();
        const note = dayNotes[String(d + 1)] || '';
        const isNatHol = /(元旦|春節|除夕|初一|初二|初三|初四|初五|228|二二八|和平紀念|清明|兒童|勞動|端午|中秋|國慶|雙十|連假|國定|補假|放假)/.test(note);
        if (dow === 0 || dow === 6 || isNatHol) holidays.push(d + 1);
      }
    }

    const nextShiftCol = lastDateCol + 1;

    // 3. 讀取所有人員
    const rawStaff = [];
    for (let r = dataStartRow; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const nameCell = row.getCell(nameCol);
      const name = getCellText(nameCell);
      if (!name || name === '月底班' || name.includes('總計')) continue;

      const id = idCol !== -1 ? getCellText(row.getCell(idCol)) : String(rawStaff.length + 1);
      const prevEnd = getCellText(row.getCell(prevEndCol));
      const nextShift = getCellText(row.getCell(nextShiftCol)).toUpperCase();
      const fillHex = getCellFillHex(nameCell);

      const isLeader = fillHex.endsWith('FFFF00');
      let detectedGroup = '';
      if (fillHex.endsWith('FCE5CD') || fillHex.endsWith('F9CB9C')) detectedGroup = 'A';
      else if (fillHex.endsWith('D9EAD3') || fillHex.endsWith('B6D7A8')) detectedGroup = 'E';
      else if (fillHex.endsWith('CFE2F3') || fillHex.endsWith('9FC5E8')) detectedGroup = 'N';

      const preShifts = [];
      const actualShifts = [];
      let nonEmptyShifts = 0;
      let aDotCount = 0;
      let lastNonEmptyDay = 0;

      for (let d = 0; d < daysInMonth; d++) {
        const rawVal = getCellText(row.getCell(firstDateCol + d));
        const cleanVal = rawVal.replace(/\s+/g, '');
        const upperVal = cleanVal.toUpperCase();
        let norm = '';
        if (upperVal === 'I') norm = 'O';
        else if (/^R[123]($|[（(])/.test(upperVal)) norm = 'R1';
        else if (/^O8/.test(upperVal)) norm = 'O8';
        else if (['A', 'E', 'N', 'O', 'C8', 'A.'].includes(upperVal)) norm = upperVal;
        else if (cleanVal) {
          if (/助教/.test(cleanVal)) {
            norm = 'R1';
          } else if (/(上課|公假|受訓|研習|進修|ACLS|BLS|EBM|PALS|ETTC)/i.test(cleanVal)) {
            norm = 'O8';
          } else if (cleanVal === '品管' || /^品管[(（]/.test(cleanVal)) {
            norm = 'A.';
          } else if (/(長假|連假|元旦|春節|過年|清明|兒童|勞動|端午|中秋|國慶|雙十|生日|畢業典禮|大傷演習|看診|回診|就醫|陪產|預休|特休|婚假|喪假|產假|事假|病假)/.test(cleanVal)) {
            norm = 'R1';
          }
        }
        actualShifts.push(norm);
        if (norm) {
          nonEmptyShifts++;
          lastNonEmptyDay = d + 1;
        }
        if (norm === 'A.') aDotCount++;

        if (norm === 'R1' || norm === 'O8' || norm === 'A.') {
          preShifts.push(norm);
        } else {
          preShifts.push('');
        }
      }

      const isAdmin = rawStaff.length === 0; // 最上方第一位預設為行政班
      // 若第 1 列行政班已在預班表填滿自己的班表（含 A / O），完整保留不洗掉
      if (isAdmin && nonEmptyShifts >= Math.floor(daysInMonth * 0.5)) {
        for (let d = 0; d < daysInMonth; d++) {
          if (actualShifts[d]) preShifts[d] = actualShifts[d];
        }
      }

      const prevHasADot = /A\./i.test(prevEnd);
      rawStaff.push({
        id,
        name,
        group: detectedGroup,
        isLeader,
        isAdmin,
        // 黃底 Leader 不誤判為新人跟班；下月班別寫 A. 或月底班有 A. 且非 Leader 才標為跟班
        isTrainee: !isAdmin && !isLeader && (aDotCount >= 12 || nextShift === 'A.' || prevHasADot),
        traineeUntilDay: 0,
        activeStartDay: 1,
        activeEndDay: (nonEmptyShifts > 0 && nonEmptyShifts < 15 && lastNonEmptyDay < daysInMonth - 5 && actualShifts.some(x => x === 'A' || x === 'E' || x === 'N')) ? lastNonEmptyDay : daysInMonth,
        prevEnd,
        nextShift: ['A', 'E', 'N'].includes(nextShift) ? nextShift : '',
        preShifts,
        actualShifts
      });
    }

    // 推論沒有底色（例如黃底 Leader）的所屬組別：往後找最近一位非黃底的組別
    for (let i = 0; i < rawStaff.length; i++) {
      if (rawStaff[i].group) continue;
      // 先看自己已排班別中最多的 A/E/N
      const counts = { A: 0, E: 0, N: 0 };
      for (const c of rawStaff[i].actualShifts) {
        if (counts[c] !== undefined) counts[c]++;
      }
      const maxC = Math.max(counts.A, counts.E, counts.N);
      if (maxC >= 5) {
        rawStaff[i].group = counts.N === maxC ? 'N' : (counts.E === maxC ? 'E' : 'A');
      } else {
        // 往後找同區塊非黃底人員的組別
        let found = 'A';
        for (let j = i + 1; j < rawStaff.length; j++) {
          if (rawStaff[j].group) { found = rawStaff[j].group; break; }
        }
        rawStaff[i].group = found;
      }
    }

    // 判斷匯入的是「預班表」還是「已排好的班表」
    const filledRatio = rawStaff.reduce((acc, p) => acc + p.actualShifts.filter(x => x === 'A' || x === 'E' || x === 'N' || x === 'O').length, 0) / Math.max(1, rawStaff.length * daysInMonth);
    const isAlreadyScheduled = filledRatio > 0.4;

    return {
      year: detectedYear,
      rocYear: detectedYear - 1911,
      month: detectedMonth,
      daysInMonth,
      holidays,
      dayNotes,
      staff: rawStaff,
      grid: isAlreadyScheduled ? rawStaff.map(p => p.actualShifts.slice()) : rawStaff.map(p => p.preShifts.slice()),
      preGrid: rawStaff.map(p => p.preShifts.slice()),
      importedSheetName: ws.name,
      allSheetNames: sheetNames,
      workbook: wb,
      isAlreadyScheduled
    };
  }

  // 建立單張班表工作表（比照原 116年1月班表 格式，並刪除「生日統計」欄）
  function buildScheduleSheet(wb, sheetName, state, staffOrderIndices) {
    const R = global.NurseRules;
    const { year, month, holidays, dayNotes, staff, grid } = state;
    const daysInMonth = R.getDaysInMonth(year, month);
    const holidaySet = new Set(holidays || []);
    const baseOff = holidaySet.size;
    const targets = state.dailyTargets || { A: 13, E: 13, N: 8 };

    const ws = wb.addWorksheet(sheetName, {
      views: [{ state: 'frozen', xSplit: 3, ySplit: 8 }]
    });

    const firstDayCol = 4; // D 欄（因刪除了原本 C 欄的生日統計）
    const lastDayCol = firstDayCol + daysInMonth - 1;
    const nextMonthCol = lastDayCol + 1;
    const offCol = nextMonthCol + 1;
    const holOffCol = offCol + 1;
    const r1Col = holOffCol + 1;
    const oCol = r1Col + 1;
    const aCol = oCol + 1;
    const eCol = aCol + 1;
    const nCol = eCol + 1;

    const firstDayLetter = colNumToLetter(firstDayCol);
    const lastDayLetter = colNumToLetter(lastDayCol);
    const dataStartRow = 9;
    const dataEndRow = dataStartRow + staffOrderIndices.length - 1;

    const thinBorder = {
      top: { style: 'thin', color: { argb: 'FFD0D7DE' } },
      left: { style: 'thin', color: { argb: 'FFD0D7DE' } },
      bottom: { style: 'thin', color: { argb: 'FFD0D7DE' } },
      right: { style: 'thin', color: { argb: 'FFD0D7DE' } }
    };
    const headerBlue = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFCFE2F3' } };
    const nextYellow = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFCC' } };
    const noteGrey = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD8D8D8' } };

    // 欄寬設定
    ws.getColumn(1).width = 5.5;  // 編號
    ws.getColumn(2).width = 10;   // 姓名
    ws.getColumn(3).width = 8.5;  // 月底班
    for (let c = firstDayCol; c <= lastDayCol; c++) ws.getColumn(c).width = 4.8;
    ws.getColumn(nextMonthCol).width = 5.5;
    ws.getColumn(offCol).width = 8.5;
    ws.getColumn(holOffCol).width = 6;
    for (let c = r1Col; c <= nCol; c++) ws.getColumn(c).width = 5;

    // Row 1 & 2: 日期與星期
    for (let d = 0; d < daysInMonth; d++) {
      const col = firstDayCol + d;
      const dt = R.makeDate(year, month, d + 1);
      const c1 = ws.getCell(1, col);
      c1.value = month + '/' + (d + 1);
      c1.fill = headerBlue;
      c1.alignment = { horizontal: 'center', vertical: 'middle' };
      c1.font = { name: '微軟正黑體', size: 10, bold: true };
      c1.border = thinBorder;

      const c2 = ws.getCell(2, col);
      c2.value = R.getWeekdayZh(dt);
      c2.fill = headerBlue;
      c2.alignment = { horizontal: 'center', vertical: 'middle' };
      c2.font = { name: '微軟正黑體', size: 9, color: { argb: holidaySet.has(d + 1) ? 'FFC00000' : 'FF000000' } };
      c2.border = thinBorder;
    }

    // Row 3~6: A / E / N / C8 每日統計公式
    const shiftRowLabels = ['A', 'E', 'N', 'C8'];
    shiftRowLabels.forEach((lbl, idx) => {
      const r = 3 + idx;
      const lblCell = ws.getCell(r, 3);
      lblCell.value = lbl;
      lblCell.font = { name: '微軟正黑體', size: 10, bold: true };
      lblCell.alignment = { horizontal: 'center', vertical: 'middle' };
      lblCell.border = thinBorder;

      for (let d = 0; d < daysInMonth; d++) {
        const col = firstDayCol + d;
        const colL = colNumToLetter(col);
        const cell = ws.getCell(r, col);
        cell.value = { formula: `COUNTIF(${colL}${dataStartRow}:${colL}${dataEndRow},"${lbl}")` };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        cell.font = { name: '微軟正黑體', size: 10, bold: true };
        cell.border = thinBorder;
      }

      // 下月班別統計
      const nmL = colNumToLetter(nextMonthCol);
      const nmCell = ws.getCell(r, nextMonthCol);
      nmCell.value = { formula: `COUNTIF(${nmL}${dataStartRow}:${nmL}${dataEndRow},"${lbl}")` };
      nmCell.alignment = { horizontal: 'center', vertical: 'middle' };
      nmCell.font = { name: '微軟正黑體', size: 10 };
      nmCell.border = thinBorder;
    });

    // Row 7: 假日 / 非假日
    for (let d = 0; d < daysInMonth; d++) {
      const col = firstDayCol + d;
      const cell = ws.getCell(7, col);
      cell.value = holidaySet.has(d + 1) ? '假日' : '非假日';
      cell.fill = headerBlue;
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      cell.font = { name: '微軟正黑體', size: 9, color: { argb: holidaySet.has(d + 1) ? 'FFC00000' : 'FF333333' } };
      cell.border = thinBorder;
    }

    // Row 8: 標題列 & 活動備註
    ws.getCell(8, 1).value = '編號';
    ws.getCell(8, 2).value = '姓名';
    ws.getCell(8, 3).value = '月底班';
    [1, 2, 3].forEach(c => {
      const cell = ws.getCell(8, c);
      cell.font = { name: '微軟正黑體', size: 10, bold: true };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      cell.border = thinBorder;
    });

    for (let d = 0; d < daysInMonth; d++) {
      const col = firstDayCol + d;
      const cell = ws.getCell(8, col);
      const note = (dayNotes && dayNotes[String(d + 1)]) || '';
      cell.value = note;
      if (note) cell.fill = noteGrey;
      cell.font = { name: '微軟正黑體', size: 9, color: { argb: note.includes('ACLS') ? 'FFC00000' : 'FF000000' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      cell.border = thinBorder;
    }

    const nextM = (month % 12) + 1;
    const rightHeaders = [
      { col: nextMonthCol, text: nextM + '月', fill: nextYellow },
      { col: offCol, text: '休假天數' },
      { col: holOffCol, text: '六日' },
      { col: r1Col, text: 'R1' },
      { col: oCol, text: 'O' },
      { col: aCol, text: 'A' },
      { col: eCol, text: 'E' },
      { col: nCol, text: 'N' }
    ];
    for (const h of rightHeaders) {
      const cell = ws.getCell(8, h.col);
      cell.value = h.text;
      if (h.fill) cell.fill = h.fill;
      cell.font = { name: '微軟正黑體', size: 10, bold: true };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      cell.border = thinBorder;
    }

    // Row 9+: 人員資料列
    staffOrderIndices.forEach((sIdx, pos) => {
      const r = dataStartRow + pos;
      const p = staff[sIdx];
      const rowShifts = grid[sIdx] || [];

      const cId = ws.getCell(r, 1);
      cId.value = /^\d+$/.test(String(p.id)) ? Number(p.id) : p.id;
      cId.alignment = { horizontal: 'center', vertical: 'middle' };
      cId.font = { name: '微軟正黑體', size: 10 };
      cId.border = thinBorder;

      const cName = ws.getCell(r, 2);
      cName.value = p.name;
      cName.alignment = { horizontal: 'center', vertical: 'middle' };
      cName.font = { name: '微軟正黑體', size: 10, bold: p.isLeader };
      cName.border = thinBorder;
      if (p.isLeader) {
        cName.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
      } else if (p.group === 'A') {
        cName.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFCE5CD' } };
      } else if (p.group === 'E') {
        cName.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9EAD3' } };
      } else if (p.group === 'N') {
        cName.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFCFE2F3' } };
      }

      const cPrev = ws.getCell(r, 3);
      cPrev.value = p.prevEnd || '';
      cPrev.alignment = { horizontal: 'center', vertical: 'middle' };
      cPrev.font = { name: '微軟正黑體', size: 9 };
      cPrev.border = thinBorder;

      for (let d = 0; d < daysInMonth; d++) {
        const col = firstDayCol + d;
        const val = R.normalizeShift(rowShifts[d] || '');
        const cell = ws.getCell(r, col);
        cell.value = val;
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        cell.font = { name: '微軟正黑體', size: 10 };
        cell.border = thinBorder;

        if (val === 'R1') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFE599' } };
          cell.font = { name: '微軟正黑體', size: 10, bold: true, color: { argb: 'FF7F6000' } };
        } else if (val === 'O') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2EFDA' } };
          cell.font = { name: '微軟正黑體', size: 10, color: { argb: 'FF274E13' } };
        } else if (val === 'O8') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF4CCCC' } };
          cell.font = { name: '微軟正黑體', size: 10, bold: true, color: { argb: 'FFCC0000' } };
        } else if (val === 'A.') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9D9D9' } };
        } else if (val === 'C8') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9D2E9' } };
          cell.font = { name: '微軟正黑體', size: 10, bold: true, color: { argb: 'FF351C75' } };
        }
      }

      // 下月班別
      const cNext = ws.getCell(r, nextMonthCol);
      cNext.value = p.nextShift || '';
      cNext.fill = nextYellow;
      cNext.alignment = { horizontal: 'center', vertical: 'middle' };
      cNext.font = { name: '微軟正黑體', size: 10 };
      cNext.border = thinBorder;

      const r1L = colNumToLetter(r1Col);
      const oL = colNumToLetter(oCol);
      const rangeStr = `${firstDayLetter}${r}:${lastDayLetter}${r}`;
      const holRangeStr = `${firstDayLetter}$7:${lastDayLetter}$7`;

      const formulas = [
        { col: offCol, formula: `${r1L}${r}+${oL}${r}` },
        { col: holOffCol, formula: `SUMPRODUCT(((${holRangeStr}="假日")*((${rangeStr}="O")+(${rangeStr}="R1"))))` },
        { col: r1Col, formula: `COUNTIF(${rangeStr},"R1")` },
        { col: oCol, formula: `COUNTIF(${rangeStr},"O")` },
        { col: aCol, formula: `COUNTIF(${rangeStr},"A")` },
        { col: eCol, formula: `COUNTIF(${rangeStr},"E")` },
        { col: nCol, formula: `COUNTIF(${rangeStr},"N")` }
      ];
      for (const f of formulas) {
        const cell = ws.getCell(r, f.col);
        cell.value = { formula: f.formula };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        cell.font = { name: '微軟正黑體', size: 10 };
        cell.border = thinBorder;
      }
    });

    // 條件格式：A/E != 13、N != 8 變紅；休假天數 < 應休 變粉紅
    const dayRangeAE = `${firstDayLetter}3:${lastDayLetter}4`;
    const dayRangeN = `${firstDayLetter}5:${lastDayLetter}5`;
    const offRange = `${colNumToLetter(offCol)}${dataStartRow}:${colNumToLetter(offCol)}${dataEndRow}`;

    ws.addConditionalFormatting({
      ref: dayRangeAE,
      rules: [
        { type: 'cellIs', operator: 'greaterThan', formulae: [String(targets.A)], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF4CCCC' } }, font: { color: { argb: 'FFCC0000' }, bold: true } } },
        { type: 'cellIs', operator: 'lessThan', formulae: [String(targets.A)], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF4CCCC' } }, font: { color: { argb: 'FFCC0000' }, bold: true } } }
      ]
    });
    ws.addConditionalFormatting({
      ref: dayRangeN,
      rules: [
        { type: 'cellIs', operator: 'greaterThan', formulae: [String(targets.N)], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF4CCCC' } }, font: { color: { argb: 'FFCC0000' }, bold: true } } },
        { type: 'cellIs', operator: 'lessThan', formulae: [String(targets.N)], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF4CCCC' } }, font: { color: { argb: 'FFCC0000' }, bold: true } } }
      ]
    });
    ws.addConditionalFormatting({
      ref: offRange,
      rules: [
        { type: 'cellIs', operator: 'lessThan', formulae: [String(baseOff)], style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFCE4D6' } } } }
      ]
    });

    return ws;
  }

  // 匯出完整 Excel（含「依班別分組」與「依編號排序」兩個工作表）
  async function exportExcelFile(state) {
    const ExcelJS = global.ExcelJS;
    if (!ExcelJS) throw new Error('ExcelJS 函式庫未載入');

    const wb = new ExcelJS.Workbook();
    wb.creator = '護理師排班系統';
    wb.created = new Date();

    const defaultIndices = state.staff.map((_, idx) => idx);
    const sortedByIdIndices = state.staff
      .map((p, idx) => ({ idx, numId: parseInt(p.id, 10) || 9999 }))
      .sort((a, b) => a.numId - b.numId || a.idx - b.idx)
      .map(x => x.idx);

    const m = state.month;
    buildScheduleSheet(wb, `${m}月班表`, state, defaultIndices);
    buildScheduleSheet(wb, `${m}月班表_依編號排序`, state, sortedByIdIndices);

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });

    const rocY = state.rocYear || (state.year - 1911);
    const fileName = `${rocY}年${m}月班表_系統匯出.xlsx`;

    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    return fileName;
  }

  global.NurseExcelIO = {
    importExcelFile,
    exportExcelFile
  };
})(window);
