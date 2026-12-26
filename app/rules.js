// 護理師排班規則檢核引擎（依據 排班規則_正式版.md v2.0）
(function (global) {
  'use strict';

  const SHIFT_CODES = ['A', 'E', 'N', 'O', 'R1', 'C8', 'O8', 'A.', ''];

  const SHIFT_LABELS = {
    'A': '白班 (08-16)',
    'E': '小夜 (16-00)',
    'N': '大夜 (00-08)',
    'O': '休假',
    'R1': '預休 (必休)',
    'C8': '支援班 (12-20)',
    'O8': '公假 (視同白班)',
    'A.': '行政/跟班 (不計人力)',
    '': '未排班'
  };

  function isOff(code) {
    return code === 'O' || code === 'R1';
  }

  function isWork(code) {
    return code === 'A' || code === 'E' || code === 'N' || code === 'C8' || code === 'O8' || code === 'A.';
  }

  function isBlank(code) {
    return !code || code === '';
  }

  function normalizeShift(code) {
    if (!code) return '';
    const c = String(code).trim();
    if (c === 'I') return 'O';
    return c;
  }

  // 解析「月底班」簡寫（如 4A1O, 2O2A, 5A., 1E3N, 2N，或「長假6/22-6/30」）成陣列，最後一項為上月最後一天
  function parsePrevEnd(str) {
    if (!str) return [];
    const s = String(str).trim();
    if (!s) return [];
    const tokens = [];
    const regex = /(\d*)(A\.|C8|O8|R1|[AENO])/gi;
    let m;
    while ((m = regex.exec(s)) !== null) {
      const count = m[1] ? parseInt(m[1], 10) : 1;
      let code = m[2].toUpperCase();
      if (code === 'A.') code = 'A.';
      for (let i = 0; i < count; i++) {
        tokens.push(code);
      }
    }
    if (tokens.length === 0 && /(長假|連假|產假|陪產|婚假|喪假|休假)/.test(s)) {
      return ['O', 'O', 'O', 'O', 'O', 'O'];
    }
    return tokens;
  }

  // 轉班最低間隔休假天數（回傳 Infinity 代表禁止）
  function minOffDaysRequired(prevWork, nextWork) {
    const p = prevWork === 'A.' ? 'A' : prevWork;
    const n = nextWork === 'A.' ? 'A' : nextWork;

    if (p === 'N') {
      if (n === 'A' || n === 'O8') return 2;
      if (n === 'E') return 1;
      if (n === 'C8') return Infinity;
      if (n === 'N') return 0;
    }
    if (p === 'E') {
      if (n === 'A' || n === 'O8' || n === 'C8') return 1;
      if (n === 'E' || n === 'N') return 0;
    }
    if (p === 'A' || p === 'O8') {
      return 0;
    }
    if (p === 'C8') {
      if (n === 'A' || n === 'O8') return 1;
      if (n === 'E' || n === 'C8' || n === 'N') return 0;
    }
    return 0;
  }

  // 日期工具（使用 UTC 避免時區偏移）
  function makeDate(y, m, d) {
    return new Date(Date.UTC(y, m - 1, d));
  }

  function addDays(date, n) {
    return new Date(date.getTime() + n * 86400000);
  }

  function diffDays(d1, d2) {
    return Math.round((d1.getTime() - d2.getTime()) / 86400000);
  }

  function formatMD(date) {
    return (date.getUTCMonth() + 1) + '/' + date.getUTCDate();
  }

  function getWeekdayZh(date) {
    const names = ['週日', '週一', '週二', '週三', '週四', '週五', '週六'];
    return names[date.getUTCDay()];
  }

  function getDaysInMonth(year, month) {
    return new Date(Date.UTC(year, month, 0)).getUTCDate();
  }

  // 計算當月重疊的所有「自然週（週一～週日）」與「四週週期（每28天）」
  function computeCalendarPeriods(year, month, cycleAnchorStr) {
    const daysInMonth = getDaysInMonth(year, month);
    const monthStart = makeDate(year, month, 1);
    const monthEnd = makeDate(year, month, daysInMonth);

    const anchorParts = (cycleAnchorStr || '2026-12-28').split('-').map(Number);
    const anchor = makeDate(anchorParts[0], anchorParts[1], anchorParts[2]);

    // 找出覆蓋 monthStart 的週一
    const startDow = monthStart.getUTCDay(); // 0=Sun, 1=Mon...
    const offsetToMon = startDow === 0 ? -6 : (1 - startDow);
    let weekStart = addDays(monthStart, offsetToMon);

    const weeks = [];
    while (weekStart <= monthEnd) {
      const weekEnd = addDays(weekStart, 6);
      const days = [];
      for (let i = 0; i < 7; i++) {
        const dt = addDays(weekStart, i);
        const relDay = diffDays(dt, monthStart); // 0..daysInMonth-1 為當月；<0 為上月；>=daysInMonth 為下月
        days.push({ date: dt, relDay });
      }
      weeks.push({
        start: weekStart,
        end: weekEnd,
        label: formatMD(weekStart) + '~' + formatMD(weekEnd),
        days,
        endsInOrBeforeMonth: weekEnd <= monthEnd
      });
      weekStart = addDays(weekStart, 7);
    }

    // 找出覆蓋當月的四週週期
    const diffFromAnchor = diffDays(monthStart, anchor);
    let cycleIdx = Math.floor(diffFromAnchor / 28);
    const cycles = [];
    while (true) {
      const cStart = addDays(anchor, cycleIdx * 28);
      const cEnd = addDays(cStart, 27);
      if (cStart > monthEnd) break;
      if (cEnd >= monthStart) {
        const days = [];
        for (let i = 0; i < 28; i++) {
          const dt = addDays(cStart, i);
          const relDay = diffDays(dt, monthStart);
          days.push({ date: dt, relDay });
        }
        cycles.push({
          index: cycleIdx + 1,
          start: cStart,
          end: cEnd,
          label: '第' + (cycleIdx + 1) + '週期 (' + formatMD(cStart) + '~' + formatMD(cEnd) + ')',
          days,
          endsInOrBeforeMonth: cEnd <= monthEnd
        });
      }
      cycleIdx++;
    }

    return { daysInMonth, monthStart, monthEnd, weeks, cycles };
  }

  // 取得某人相對於當月第1天（relDay=0）的班別（支援上月 prevMonthDays 或 prevEnd）
  function getShiftAtRelDay(person, shiftsRow, relDay) {
    if (relDay >= 0 && relDay < shiftsRow.length) {
      return normalizeShift(shiftsRow[relDay]);
    }
    if (relDay < 0) {
      if (person.prevMonthDays && person.prevMonthDays.length > 0) {
        const idx = person.prevMonthDays.length + relDay;
        if (idx >= 0 && idx < person.prevMonthDays.length) {
          return normalizeShift(person.prevMonthDays[idx]);
        }
      }
      const prevTokens = parsePrevEnd(person.prevEnd);
      const idx = prevTokens.length + relDay;
      if (idx >= 0 && idx < prevTokens.length) {
        return normalizeShift(prevTokens[idx]);
      }
    }
    return null; // 未知（跨出資料範圍）
  }

  // 計算當月是否有連續 >= 5 天的申請長假（連續 R1，不含 O8，亦不因系統補休 O 誤判）
  function hasLongLeaveInMonth(shiftsRow, preRow) {
    const src = (preRow && preRow.length) ? preRow : shiftsRow;
    let run = 0;
    for (let d = 0; d < src.length; d++) {
      if (src[d] === 'R1') {
        run++;
        if (run >= 5) return true;
      } else {
        run = 0;
      }
    }
    return false;
  }

  // 完整評估整張班表
  function evaluateSchedule(state) {
    const { year, month, cycleAnchorDate, holidays, staff, grid, preGrid } = state;
    const cal = computeCalendarPeriods(year, month, cycleAnchorDate);
    const daysInMonth = cal.daysInMonth;
    const holidaySet = new Set(holidays || []);
    const baseOffTarget = holidaySet.size; // 依國定假日+六日計算之應休天數
    const targets = state.dailyTargets || { A: 13, E: 13, N: 8 };

    const issues = [];
    let issueSeq = 1;
    function addIssue(severity, category, staffIdx, dayIdx, title, detail) {
      issues.push({
        id: 'iss_' + (issueSeq++),
        severity,
        category,
        staffIdx,
        dayIdx,
        title,
        detail
      });
    }

    // 1. 每日人力與 Leader 統計
    const dailyStats = [];
    for (let d = 0; d < daysInMonth; d++) {
      const st = {
        day: d + 1,
        A: 0, E: 0, N: 0, C8: 0, O8: 0, ADot: 0, O: 0, R1: 0, blank: 0,
        leadersA: 0, leadersE: 0, leadersN: 0,
        hasError: false,
        suggestC8: false
      };
      for (let i = 0; i < staff.length; i++) {
        const p = staff[i];
        const code = normalizeShift((grid[i] && grid[i][d]) || '');
        if (code === 'A') {
          st.A++;
          if (p.isLeader) st.leadersA++;
        } else if (code === 'E') {
          st.E++;
          if (p.isLeader) st.leadersE++;
        } else if (code === 'N') {
          st.N++;
          if (p.isLeader) st.leadersN++;
        } else if (code === 'C8') {
          st.C8++;
        } else if (code === 'O8') {
          st.O8++;
        } else if (code === 'A.') {
          st.ADot++;
        } else if (code === 'O') {
          st.O++;
        } else if (code === 'R1') {
          st.R1++;
        } else {
          // 僅計算在職區間內的空白
          const activeStart = p.activeStartDay || 1;
          const activeEnd = p.activeEndDay || daysInMonth;
          if (d + 1 >= activeStart && d + 1 <= activeEnd) {
            st.blank++;
          }
        }
      }

      const dateLabel = month + '/' + (d + 1);
      if (st.A !== targets.A) {
        st.hasError = true;
        const diff = st.A - targets.A;
        addIssue('error', '每日人力', -1, d,
          `${dateLabel} 白班(A)人數不符 (${st.A}/${targets.A})`,
          diff < 0 ? `缺少 ${-diff} 人（若無法湊齊，可考慮由 E 班抽調 C8 或插花支援）` : `多出 ${diff} 人`
        );
      }
      if (st.E !== targets.E) {
        st.hasError = true;
        const diff = st.E - targets.E;
        addIssue('error', '每日人力', -1, d,
          `${dateLabel} 小夜(E)人數不符 (${st.E}/${targets.E})`,
          diff < 0 ? `缺少 ${-diff} 人（若無法湊齊，可考慮由 A 班抽調 C8 或插花支援）` : `多出 ${diff} 人`
        );
      }
      if (st.N !== targets.N) {
        st.hasError = true;
        const diff = st.N - targets.N;
        addIssue('error', '每日人力', -1, d,
          `${dateLabel} 大夜(N)人數不符 (${st.N}/${targets.N})`,
          diff < 0 ? `缺少 ${-diff} 人` : `多出 ${diff} 人`
        );
      }

      // 若 A 或 E 任一邊不足 13 人且未補 C8，標記建議 C8 提醒
      if ((st.A < targets.A && st.E >= targets.E) || (st.E < targets.E && st.A >= targets.A)) {
        st.suggestC8 = true;
      }

      if (st.leadersA < 1) {
        st.hasError = true;
        addIssue('error', 'Leader覆蓋', -1, d,
          `${dateLabel} 白班(A)缺少 Leader`,
          '每日白班至少須有 1 位黃底 Leader 上班'
        );
      }
      if (st.leadersE < 1) {
        st.hasError = true;
        addIssue('error', 'Leader覆蓋', -1, d,
          `${dateLabel} 小夜(E)缺少 Leader`,
          '每日小夜至少須有 1 位黃底 Leader 上班'
        );
      }
      if (st.leadersN < 1) {
        st.hasError = true;
        addIssue('error', 'Leader覆蓋', -1, d,
          `${dateLabel} 大夜(N)缺少 Leader`,
          '每日大夜至少須有 1 位黃底 Leader 上班'
        );
      }

      dailyStats.push(st);
    }

    // 2. 逐位人員檢核
    const staffStats = [];
    for (let i = 0; i < staff.length; i++) {
      const p = staff[i];
      const row = (grid[i] || []).map(normalizeShift);
      const preRow = (preGrid && preGrid[i] ? preGrid[i] : p.preShifts || []).map(normalizeShift);
      const activeStart = p.activeStartDay || 1;
      const activeEnd = p.activeEndDay || daysInMonth;
      const isFullMonthActive = (activeStart === 1 && activeEnd === daysInMonth);

      const cellIssues = Array.from({ length: daysInMonth }, () => []);
      let r1Count = 0, oCount = 0, aCount = 0, eCount = 0, nCount = 0, c8Count = 0, o8Count = 0, aDotCount = 0;
      let holidayOff = 0;
      let crossGroupDays = 0;

      // 預班 R1 覆蓋檢查 & 基本統計
      for (let d = 0; d < daysInMonth; d++) {
        const code = row[d] || '';
        const preCode = preRow[d] || '';
        if (preCode === 'R1' && code !== 'R1') {
          const msg = `預休 R1 被覆蓋為「${code || '空白'}」`;
          cellIssues[d].push({ severity: 'error', msg });
          addIssue('error', 'R1預休', i, d, `${p.name} ${month}/${d + 1} 覆蓋預休 R1`, msg);
        }

        if (code === 'R1') r1Count++;
        else if (code === 'O') oCount++;
        else if (code === 'A') aCount++;
        else if (code === 'E') eCount++;
        else if (code === 'N') nCount++;
        else if (code === 'C8') c8Count++;
        else if (code === 'O8') o8Count++;
        else if (code === 'A.') aDotCount++;

        if (isOff(code) && holidaySet.has(d + 1)) {
          holidayOff++;
        }

        // N組不得排 C8
        if (code === 'C8' && p.group === 'N') {
          const msg = '大夜班(N組)人員不得安排 C8 支援班';
          cellIssues[d].push({ severity: 'error', msg });
          addIssue('error', 'C8限制', i, d, `${p.name} ${month}/${d + 1} 違規排 C8`, msg);
        }

        // 插花統計（排除月初前3天上月銜接、月底最後5天下月提前轉班）
        if ((code === 'A' || code === 'E' || code === 'N') && code !== p.group) {
          const isStartTransition = d < 3;
          const isEndTransition = d >= daysInMonth - 5 && p.nextShift && code === p.nextShift;
          if (!isStartTransition && !isEndTransition) {
            crossGroupDays++;
            cellIssues[d].push({ severity: 'info', msg: `插花班（原屬 ${p.group} 組，此日上 ${code}）` });
          }
        }
      }

      // 連續上班天數與轉班間隔檢查（含跨月上月底銜接）
      const prevTokens = parsePrevEnd(p.prevEnd);
      const prevLen = (p.prevMonthDays && p.prevMonthDays.length > 0) ? p.prevMonthDays.length : prevTokens.length;
      let consecWork = 0;
      let consecPureO = 0;
      let maxConsecWork = 0;
      let lastWorkCode = null;
      let offSinceLastWork = 0;

      // 先掃描上月底（最多往前推 10 天）
      const lookback = Math.min(prevLen, 10);
      for (let rel = -lookback; rel < 0; rel++) {
        const c = getShiftAtRelDay(p, row, rel);
        if (isWork(c)) {
          consecWork++;
          consecPureO = 0;
          lastWorkCode = c;
          offSinceLastWork = 0;
        } else if (c === 'O') {
          consecWork = 0;
          consecPureO++;
          offSinceLastWork++;
        } else if (c === 'R1') {
          consecWork = 0;
          consecPureO = 0;
          offSinceLastWork++;
        }
      }

      for (let d = 0; d < daysInMonth; d++) {
        const code = row[d] || '';
        if (isWork(code)) {
          // 檢查轉班間隔
          if (lastWorkCode) {
            const req = minOffDaysRequired(lastWorkCode, code);
            if (req === Infinity) {
              const msg = `禁止由 ${lastWorkCode} 轉換為 ${code}`;
              cellIssues[d].push({ severity: 'error', msg });
              addIssue('error', '轉班限制', i, d, `${p.name} ${month}/${d + 1} 禁止轉班 (${lastWorkCode}→${code})`, msg);
            } else if (offSinceLastWork < req) {
              const msg = `${lastWorkCode} → ${code} 需休 ${req} 天，目前僅休 ${offSinceLastWork} 天`;
              cellIssues[d].push({ severity: 'error', msg });
              addIssue('error', '轉班限制', i, d, `${p.name} ${month}/${d + 1} 轉班休息不足 (${lastWorkCode}→${code})`, msg);
            }
          }

          consecWork++;
          consecPureO = 0;
          if (consecWork > maxConsecWork) maxConsecWork = consecWork;

          if (consecWork > 4 && !p.isAdmin) {
            const msg = `連續上班第 ${consecWork} 天（上限 4 天）`;
            cellIssues[d].push({ severity: 'error', msg });
            addIssue('error', '連上上限', i, d, `${p.name} ${month}/${d + 1} 連續上班超過 4 天`, msg);
          }

          lastWorkCode = code;
          offSinceLastWork = 0;
        } else if (code === 'O') {
          consecWork = 0;
          consecPureO++;
          offSinceLastWork++;

          // 規則：除 R1 外，不得連休超過 2 天 O（第 3 天即違規）
          if (consecPureO >= 3) {
            const msg = `除 R1 外不得連休超過 2 天（已連休 ${consecPureO} 天 O）`;
            cellIssues[d].push({ severity: 'error', msg });
            addIssue('error', '連休上限', i, d, `${p.name} ${month}/${d + 1} 連休超過 2 天 (${consecPureO}天O)`, msg);
          }

          // 規則：R1 前後不得安排休假 O
          const prevC = d > 0 ? row[d - 1] : getShiftAtRelDay(p, row, -1);
          const nextC = d + 1 < daysInMonth ? row[d + 1] : null;
          if (prevC === 'R1' || nextC === 'R1') {
            const msg = 'R1 預休前後不得再安排休假 O';
            cellIssues[d].push({ severity: 'error', msg });
            addIssue('error', 'R1前後禁休', i, d, `${p.name} ${month}/${d + 1} 於 R1 前後排休`, msg);
          }
        } else if (code === 'R1') {
          consecWork = 0;
          consecPureO = 0;
          offSinceLastWork++;
        } else {
          // 空白（離職或未排）
          consecWork = 0;
          consecPureO = 0;
          offSinceLastWork++;
        }
      }

      // 每週一～週日至少休 1 天檢核
      const weekStats = [];
      for (const wk of cal.weeks) {
        let offDays = 0;
        let knownDays = 0;
        let activeDaysInWeek = 0;
        let lastActiveDayInMonth = -1;
        for (const item of wk.days) {
          if (item.relDay >= 0 && item.relDay < daysInMonth) {
            const dayNum = item.relDay + 1;
            if (dayNum >= activeStart && dayNum <= activeEnd) {
              activeDaysInWeek++;
              lastActiveDayInMonth = item.relDay;
            }
          }
          const c = getShiftAtRelDay(p, row, item.relDay);
          if (c !== null && c !== '') {
            knownDays++;
            if (isOff(c)) offDays++;
          }
        }
        const violated = wk.endsInOrBeforeMonth && activeDaysInWeek >= 4 && offDays < 1 && knownDays >= 5;
        weekStats.push({ label: wk.label, offDays, knownDays, violated });
        if (violated && lastActiveDayInMonth >= 0) {
          const msg = `自然週 ${wk.label} 休假 0 天（每週至少須休 1 天）`;
          cellIssues[lastActiveDayInMonth].push({ severity: 'error', msg });
          addIssue('error', '每週休假', i, lastActiveDayInMonth, `${p.name} 週 ${wk.label} 未排休`, msg);
        }
      }

      // 四週週期合計至少休 8 天檢核
      const cycleStats = [];
      for (const cy of cal.cycles) {
        let offDays = 0;
        let knownDays = 0;
        let lastDayInMonth = -1;
        for (const item of cy.days) {
          if (item.relDay >= 0 && item.relDay < daysInMonth) {
            lastDayInMonth = item.relDay;
          }
          const c = getShiftAtRelDay(p, row, item.relDay);
          if (c !== null && c !== '') {
            knownDays++;
            if (isOff(c)) offDays++;
          }
        }
        // 若此四週週期在本月內結束，檢查是否 >= 8 天（若缺少上月最後幾天紀錄則按比例提示）
        const missingPrevDays = 28 - knownDays;
        const violated = cy.endsInOrBeforeMonth && isFullMonthActive && (offDays + missingPrevDays < 8);
        const maybeShort = cy.endsInOrBeforeMonth && isFullMonthActive && !violated && offDays < 8 && missingPrevDays > 0;
        cycleStats.push({
          label: cy.label,
          offDays,
          knownDays,
          endsInOrBeforeMonth: cy.endsInOrBeforeMonth,
          violated,
          maybeShort
        });
        if (violated && lastDayInMonth >= 0) {
          addIssue('error', '四週週期', i, lastDayInMonth,
            `${p.name} ${cy.label} 休假不足 (${offDays}/8 天)`,
            `固定四週週期內合計僅休 ${offDays} 天（規定至少 8 天）`
          );
        } else if (maybeShort && lastDayInMonth >= 0) {
          addIssue('warn', '四週週期', i, lastDayInMonth,
            `${p.name} ${cy.label} 已知休假 ${offDays}/8 天（含跨月未完整天數）`,
            `週期內已知 ${knownDays} 天中休 ${offDays} 天，尚有 ${missingPrevDays} 天跨月紀錄未載入，請確認合計滿 8 天`
          );
        }
      }

      // 月應休天數檢核（以 應休-1 為基準，不能太少，也不能超過上限）
      const offTotal = r1Count + oCount;
      const hasLongLeave = hasLongLeaveInMonth(row, preRow);
      const minOffGoal = hasLongLeave ? (baseOffTarget + 1) : (baseOffTarget - 1);
      // 嚴格控制上限：一般人員建議不超過「應休天數」（理想為 應休-1），長假人員建議不超過「應休+1」（除非單 R1 已超過）
      const maxOffGoal = hasLongLeave ? Math.max(baseOffTarget + 1, r1Count + 4) : Math.max(baseOffTarget, r1Count + 3);
      const isShortOff = isFullMonthActive && offTotal < minOffGoal;
      const isOverOff = isFullMonthActive && !p.isAdmin && offTotal > maxOffGoal;
      if (isShortOff) {
        addIssue('warn', '月休不足', i, -1,
          `${p.name} 月休不足 (${offTotal}/${minOffGoal} 天)`,
          hasLongLeave
            ? `當月有連續 5 天以上長假，應休目標 ${minOffGoal} 天（應休 ${baseOffTarget} + 1），目前 ${offTotal} 天`
            : `當月應休 ${baseOffTarget} 天，一般人員目標至少 ${minOffGoal} 天（應休 - 1），目前 ${offTotal} 天`
        );
      } else if (isOverOff) {
        addIssue('warn', '休假過多', i, -1,
          `${p.name} 休假過多 (${offTotal} 天，上限 ${maxOffGoal} 天)`,
          hasLongLeave
            ? `長假人員建議休 ${minOffGoal}~${maxOffGoal} 天，目前排了 ${offTotal} 天`
            : `當月應休 ${baseOffTarget} 天，一般人員建議休 ${minOffGoal}~${maxOffGoal} 天（勿超過），目前排了 ${offTotal} 天`
        );
      }

      // E / N 班包班至少 15 天檢核
      let isShortEN = false;
      if (isFullMonthActive && p.group === 'E' && eCount < 15) {
        isShortEN = true;
        addIssue('warn', '夜班天數', i, -1,
          `${p.name} 小夜(E)不足 15 天 (${eCount} 天)`,
          `E 班人員當月小夜至少需上滿 15 天，目前僅 ${eCount} 天`
        );
      }
      if (isFullMonthActive && p.group === 'N' && nCount < 15) {
        isShortEN = true;
        addIssue('warn', '夜班天數', i, -1,
          `${p.name} 大夜(N)不足 15 天 (${nCount} 天)`,
          `N 班人員當月大夜至少需上滿 15 天，目前僅 ${nCount} 天`
        );
      }

      staffStats.push({
        offTotal,
        holidayOff,
        r1Count,
        oCount,
        aCount,
        eCount,
        nCount,
        c8Count,
        o8Count,
        aDotCount,
        maxConsecWork,
        hasLongLeave,
        minOffGoal,
        maxOffGoal,
        isShortOff,
        isOverOff,
        isShortEN,
        crossGroupDays,
        weekStats,
        cycleStats,
        cellIssues
      });
    }

    // 3. 檢查各組正式人力是否過剩（若數學上平均休假 > 應休天數，提示使用者勾選行政/跟班 A.）
    for (const grp of ['A', 'E', 'N']) {
      let formalMembers = 0;
      let totalActiveDays = 0;
      for (let i = 0; i < staff.length; i++) {
        const p = staff[i];
        if (p.group !== grp || p.isTrainee || p.isAdmin) continue;
        formalMembers++;
        const aDays = (p.activeEndDay || daysInMonth) - (p.activeStartDay || 1) + 1;
        const trainDays = p.traineeUntilDay || 0;
        totalActiveDays += Math.max(0, aDays - trainDays);
      }
      const needTotal = targets[grp] * daysInMonth;
      if (formalMembers > 0) {
        const avgAvailOff = (totalActiveDays - needTotal) / formalMembers;
        if (avgAvailOff > baseOffTarget + 0.25) {
          addIssue('warn', '人力配置提示', -1, -1,
            `${grp}組正式人力偏多（${formalMembers}人，平均被迫休 ${avgAvailOff.toFixed(1)} 天）`,
            `因每日固定排 ${targets[grp]} 人，${formalMembers} 位正式人員分攤後每人平均休假會超過 ${baseOffTarget} 天。若有「新人跟班(A.)」或中途離職者，請點上方「👥 行政/跟班(A.)」勾選後再重排！`
          );
        }
      }
    }

    // 排序提醒：error 在前，warn 在後
    issues.sort((a, b) => {
      if (a.severity !== b.severity) return a.severity === 'error' ? -1 : 1;
      if (a.dayIdx !== b.dayIdx) return a.dayIdx - b.dayIdx;
      return a.staffIdx - b.staffIdx;
    });

    const activeHolidayOffs = staffStats
      .filter((_, i) => (staff[i].activeStartDay || 1) === 1 && (staff[i].activeEndDay || daysInMonth) === daysInMonth)
      .map(s => s.holidayOff);
    const avgHolidayOff = activeHolidayOffs.length
      ? (activeHolidayOffs.reduce((a, b) => a + b, 0) / activeHolidayOffs.length)
      : 0;

    return {
      cal,
      baseOffTarget,
      dailyStats,
      staffStats,
      issues,
      summary: {
        errorCount: issues.filter(x => x.severity === 'error').length,
        warnCount: issues.filter(x => x.severity === 'warn').length,
        perfectDays: dailyStats.filter(d => !d.hasError).length,
        totalDays: daysInMonth,
        avgHolidayOff: Number(avgHolidayOff.toFixed(1)),
        minHolidayOff: activeHolidayOffs.length ? Math.min(...activeHolidayOffs) : 0,
        maxHolidayOff: activeHolidayOffs.length ? Math.max(...activeHolidayOffs) : 0
      }
    };
  }

  global.NurseRules = {
    SHIFT_CODES,
    SHIFT_LABELS,
    isOff,
    isWork,
    isBlank,
    normalizeShift,
    parsePrevEnd,
    minOffDaysRequired,
    makeDate,
    addDays,
    diffDays,
    formatMD,
    getWeekdayZh,
    getDaysInMonth,
    computeCalendarPeriods,
    getShiftAtRelDay,
    hasLongLeaveInMonth,
    evaluateSchedule
  };
})(window);
