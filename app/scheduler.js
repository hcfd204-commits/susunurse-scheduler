// 自動試排演算法 v3（貼近人工手感：2~4天班配1~2天休、月初延續上月班別、月底成對提前轉班、嚴守人數與休假上下限）
(function (global) {
  'use strict';

  // 檢查單一員工的整月排班硬性違規（連上>4、轉班不足、每週0休、四週<8）
  function checkPersonHardPenalty(person, row, cal, daysInMonth, R) {
    const activeStart = person.activeStartDay || 1;
    const activeEnd = person.activeEndDay || daysInMonth;
    const isFull = activeStart === 1 && activeEnd === daysInMonth;
    let penalty = 0;

    const prevTokens = R.parsePrevEnd(person.prevEnd);
    const prevLen = (person.prevMonthDays && person.prevMonthDays.length > 0) ? person.prevMonthDays.length : prevTokens.length;
    const lookback = Math.min(prevLen, 10);

    let consec = 0;
    let consecPureO = 0;
    let lastWork = null;
    let offSince = 0;

    for (let rel = -lookback; rel < 0; rel++) {
      const c = R.getShiftAtRelDay(person, row, rel);
      if (R.isWork(c)) {
        consec++;
        consecPureO = 0;
        lastWork = c;
        offSince = 0;
      } else if (c === 'O') {
        consec = 0;
        consecPureO++;
        offSince++;
      } else if (c === 'R1') {
        consec = 0;
        consecPureO = 0;
        offSince++;
      }
    }

    for (let d = 0; d < daysInMonth; d++) {
      const c = row[d] || '';
      if (R.isWork(c)) {
        if (lastWork) {
          const req = R.minOffDaysRequired(lastWork, c);
          if (req === Infinity) penalty += 2000;
          else if (offSince < req) penalty += 1000;
        }
        consec++;
        consecPureO = 0;
        if (consec > 4 && !person.isAdmin) {
          penalty += 800 * (consec - 4);
        }
        lastWork = c;
        offSince = 0;
      } else if (c === 'O') {
        consec = 0;
        consecPureO++;
        offSince++;
        // 硬規則：除 R1 外不得連休超過 2 天 O（第 3 天即重罰）
        if (consecPureO >= 3) {
          penalty += 900 * (consecPureO - 2);
        }
        // 硬規則：R1 前後不得排休假 O
        const prevC = d > 0 ? row[d - 1] : R.getShiftAtRelDay(person, row, -1);
        const nextC = d + 1 < daysInMonth ? row[d + 1] : null;
        if (prevC === 'R1' || nextC === 'R1') {
          penalty += 900;
        }
      } else if (c === 'R1') {
        consec = 0;
        consecPureO = 0;
        offSince++;
      } else {
        consec = 0;
        consecPureO = 0;
        offSince++;
      }
    }

    // 每週至少休 1 天
    for (const wk of cal.weeks) {
      if (!wk.endsInOrBeforeMonth) continue;
      let offDays = 0, knownDays = 0, activeDays = 0;
      for (const item of wk.days) {
        if (item.relDay >= 0 && item.relDay < daysInMonth) {
          if (item.relDay + 1 >= activeStart && item.relDay + 1 <= activeEnd) activeDays++;
        }
        const c = R.getShiftAtRelDay(person, row, item.relDay);
        if (c !== null && c !== '') {
          knownDays++;
          if (R.isOff(c)) offDays++;
        }
      }
      if (activeDays >= 4 && knownDays >= 5 && offDays < 1) {
        penalty += 700;
      }
    }

    // 四週週期至少休 8 天
    if (isFull) {
      for (const cy of cal.cycles) {
        if (!cy.endsInOrBeforeMonth) continue;
        let offDays = 0, knownDays = 0;
        for (const item of cy.days) {
          const c = R.getShiftAtRelDay(person, row, item.relDay);
          if (c !== null && c !== '') {
            knownDays++;
            if (R.isOff(c)) offDays++;
          }
        }
        const missingPrev = 28 - knownDays;
        if (offDays + missingPrev < 8) {
          penalty += 600 * (8 - (offDays + missingPrev));
        }
      }
    }

    return penalty;
  }

  // 計算單人排班節奏懲罰（避免無故連休 3 天以上 O、避免「休-上-休」單日碎班）
  function calcRhythmPenalty(row, R) {
    let pen = 0;
    let pureO = 0;
    let workRun = 0;
    for (let d = 0; d < row.length; d++) {
      const c = row[d] || '';
      if (c === 'O') {
        if (workRun === 1) pen += 14; // 單日碎班 O-Work-O
        workRun = 0;
        pureO++;
        if (pureO >= 3) pen += 35 * (pureO - 2); // 無故連休 >= 3 天純 O
      } else if (c === 'R1') {
        workRun = 0;
        pureO = 0;
      } else if (R.isWork(c)) {
        pureO = 0;
        workRun++;
      } else {
        pureO = 0;
        workRun = 0;
      }
    }
    return pen;
  }

  function canPlaceShiftAtDay(person, row, preRow, d, code, cal, daysInMonth, R) {
    const activeStart = person.activeStartDay || 1;
    const activeEnd = person.activeEndDay || daysInMonth;
    if (d + 1 < activeStart || d + 1 > activeEnd) return false;
    if (preRow[d] && preRow[d] !== '' && preRow[d] !== code) return false;

    const old = row[d];
    row[d] = code;

    const prevTokens = R.parsePrevEnd(person.prevEnd);
    const prevLen = (person.prevMonthDays && person.prevMonthDays.length > 0) ? person.prevMonthDays.length : prevTokens.length;
    const startRel = Math.max(-Math.min(prevLen, 10), d - 6);
    const endDay = Math.min(daysInMonth - 1, d + 4);

    let consec = 0, lastWork = null, offSince = 0, ok = true;
    for (let rel = startRel; rel <= endDay; rel++) {
      const c = R.getShiftAtRelDay(person, row, rel);
      if (R.isWork(c)) {
        if (lastWork) {
          const req = R.minOffDaysRequired(lastWork, c);
          if (req === Infinity || offSince < req) {
            if (rel >= d) { ok = false; break; }
          }
        }
        consec++;
        if (consec > 4 && !person.isAdmin && rel >= d) {
          ok = false;
          break;
        }
        lastWork = c;
        offSince = 0;
      } else if (R.isOff(c)) {
        consec = 0;
        offSince++;
      } else {
        consec = 0;
        offSince++;
      }
    }

    if (ok && R.isWork(code)) {
      for (const wk of cal.weeks) {
        const lastItem = wk.days[wk.days.length - 1];
        if (lastItem.relDay === d) {
          let offInWeek = 0;
          for (const item of wk.days) {
            if (R.isOff(R.getShiftAtRelDay(person, row, item.relDay))) offInWeek++;
          }
          if (offInWeek === 0) ok = false;
          break;
        }
      }
    }

    row[d] = old;
    return ok;
  }

  function computeExactTargets(staff, grid, baseOff, daysInMonth, targets) {
    const personTargetOff = new Array(staff.length).fill(baseOff);
    const hasLongPre = staff.map((_, i) => {
      let run = 0;
      for (let d = 0; d < daysInMonth; d++) {
        if (grid[i][d] === 'R1') {
          run++;
          if (run >= 5) return true;
        } else run = 0;
      }
      return false;
    });

    for (const grp of ['A', 'E', 'N']) {
      const members = [];
      let totalCapacityDays = 0;
      let fixedNonShiftWork = 0;
      for (let i = 0; i < staff.length; i++) {
        const p = staff[i];
        if (p.group !== grp || p.isTrainee || p.isAdmin) continue;
        const activeDays = (p.activeEndDay || daysInMonth) - (p.activeStartDay || 1) + 1;
        const trainDays = p.traineeUntilDay || 0;
        totalCapacityDays += Math.max(0, activeDays - trainDays);
        for (let d = trainDays; d < daysInMonth; d++) {
          if (grid[i][d] === 'O8' || grid[i][d] === 'A.') fixedNonShiftWork++;
        }
        members.push(i);
      }

      const requiredShiftDays = targets[grp] * daysInMonth;
      const totalAvailOff = Math.max(0, totalCapacityDays - fixedNonShiftWork - requiredShiftDays);

      let reservedOff = 0;
      const normalMembers = [];
      for (const i of members) {
        const p = staff[i];
        const activeDays = (p.activeEndDay || daysInMonth) - (p.activeStartDay || 1) + 1;
        const r1Cnt = grid[i].filter(c => c === 'R1').length;
        if (activeDays < daysInMonth) {
          const t = Math.max(r1Cnt, Math.round(activeDays * ((baseOff - 1) / daysInMonth)));
          personTargetOff[i] = t;
          reservedOff += t;
        } else if (hasLongPre[i]) {
          // 長假者目標 = 應休 + 1（除非單純 R1 已達 9 天如陪產假）
          const t = Math.max(baseOff + 1, r1Cnt + 3);
          personTargetOff[i] = t;
          reservedOff += t;
        } else {
          normalMembers.push(i);
        }
      }

      // 優先鎖定「應休 - 1」，最多不超過「應休」（除非組內正式人力過剩）
      const remOff = Math.max(0, totalAvailOff - reservedOff);
      const rawAvg = normalMembers.length > 0 ? (remOff / normalMembers.length) : (baseOff - 1);
      const clampedAvg = Math.max(baseOff - 1, Math.min(baseOff, rawAvg));
      const floorT = Math.floor(clampedAvg);
      const ceilT = Math.ceil(clampedAvg);
      const numCeil = Math.round((clampedAvg - floorT) * normalMembers.length);

      normalMembers.forEach((idx, pos) => {
        personTargetOff[idx] = pos < numCeil ? ceilT : floorT;
      });
    }

    for (let i = 0; i < staff.length; i++) {
      if (staff[i].isTrainee || staff[i].isAdmin) personTargetOff[i] = baseOff - 1;
    }

    return personTargetOff;
  }

  function runSingleAttempt(state, options, seedVal) {
    const R = global.NurseRules;
    const { year, month, cycleAnchorDate, holidays, staff, preGrid } = state;
    const cal = R.computeCalendarPeriods(year, month, cycleAnchorDate);
    const daysInMonth = cal.daysInMonth;
    const holidaySet = new Set(holidays || []);
    const baseOff = holidaySet.size;
    const targets = state.dailyTargets || { A: 13, E: 13, N: 8 };
    const allowCrossGroup = options.allowCrossGroup !== false;

    let rng = seedVal || 12345;
    function rand() {
      rng = (rng * 1664525 + 1013904223) % 4294967296;
      return rng / 4294967296;
    }

    // 0. 初始化班表：鎖定預班格（R1, O8, A.）與使用者手動鎖定格（lockedGrid）
    const grid = [];
    const locked = [];
    for (let i = 0; i < staff.length; i++) {
      const p = staff[i];
      const preRow = (preGrid && preGrid[i] ? preGrid[i] : p.preShifts || []).map(R.normalizeShift);
      const curRow = (state.grid && state.grid[i] ? state.grid[i] : []).map(R.normalizeShift);
      const userLockRow = (state.lockedGrid && state.lockedGrid[i]) || [];
      const row = new Array(daysInMonth).fill('');
      const lockRow = new Array(daysInMonth).fill(false);
      const activeStart = p.activeStartDay || 1;
      const activeEnd = p.activeEndDay || daysInMonth;

      for (let d = 0; d < daysInMonth; d++) {
        if (d + 1 < activeStart || d + 1 > activeEnd) {
          row[d] = '';
          lockRow[d] = true;
        } else if (userLockRow[d]) {
          row[d] = curRow[d] || '';
          lockRow[d] = true;
        } else if (preRow[d] === 'R1' || preRow[d] === 'O8' || preRow[d] === 'A.') {
          row[d] = preRow[d];
          lockRow[d] = true;
        } else if (p.isAdmin && (preRow[d] === 'A' || preRow[d] === 'E' || preRow[d] === 'N' || preRow[d] === 'O')) {
          row[d] = preRow[d];
          lockRow[d] = true;
        }
      }
      grid.push(row);
      locked.push(lockRow);
    }

    // 0.5 月初延續上月底班別支援（例如 A 組人員上月底為 2N，若 1/1~1/2 大夜缺人，優先讓其延續 N 再休 2 天轉白班）
    const groups = ['A', 'E', 'N'];
    for (const grp of groups) {
      for (let d = 0; d < 2; d++) {
        // 計算該組在 d 日真正可上班的人數
        let availInGroup = 0;
        for (let i = 0; i < staff.length; i++) {
          const p = staff[i];
          if (p.group !== grp || p.isTrainee) continue;
          if (p.traineeUntilDay && d + 1 <= p.traineeUntilDay) continue;
          if (grid[i][d] === grp) { availInGroup++; continue; }
          if (locked[i][d]) continue;
          const preRow = (preGrid && preGrid[i] ? preGrid[i] : p.preShifts || []).map(R.normalizeShift);
          if (canPlaceShiftAtDay(p, grid[i], preRow, d, grp, cal, daysInMonth, R)) availInGroup++;
        }
        let shortage = targets[grp] - availInGroup;
        if (shortage <= 0) continue;

        // 尋找其他組中「上月底最後一個上班班別正好是 grp」的人延續支援（含未鎖定行政班月底 2N、以及 4E1O 等月底剛休一天者）
        for (let i = 0; i < staff.length; i++) {
          if (shortage <= 0) break;
          const p = staff[i];
          if (p.group === grp || p.isTrainee || locked[i][d]) continue;
          const prevTokens = R.parsePrevEnd(p.prevEnd);
          if (!prevTokens.length) continue;
          let lastPrevWork = '';
          for (let k = prevTokens.length - 1; k >= 0; k--) {
            if (R.isWork(prevTokens[k])) { lastPrevWork = prevTokens[k]; break; }
          }
          // 若前一天就是 grp（或在 d=0 時上月底最後一個工作班別就是 grp）
          const prevDayShift = d === 0 ? lastPrevWork : grid[i][d - 1];
          if (prevDayShift !== grp) continue;
          const preRow = (preGrid && preGrid[i] ? preGrid[i] : p.preShifts || []).map(R.normalizeShift);
          if (canPlaceShiftAtDay(p, grid[i], preRow, d, grp, cal, daysInMonth, R)) {
            grid[i][d] = grp;
            locked[i][d] = true; // 鎖定此月初延續班
            shortage--;
          }
        }
      }
    }

    const personTargetOff = computeExactTargets(staff, grid, baseOff, daysInMonth, targets);

    // 1. 全月新人跟班（isTrainee）與半月跟班區間（traineeUntilDay）：排 A. 與 O，維持 2~4 天班配 1~2 天休
    for (let i = 0; i < staff.length; i++) {
      const p = staff[i];
      const trainEnd = p.isTrainee ? daysInMonth : (p.traineeUntilDay || 0);
      if (trainEnd <= 0) continue;

      const row = grid[i];
      const preRow = (preGrid && preGrid[i] ? preGrid[i] : p.preShifts || []).map(R.normalizeShift);
      let offCount = row.slice(0, trainEnd).filter(R.isOff).length;
      const wantOff = p.isTrainee ? personTargetOff[i] : Math.round(trainEnd * (baseOff / daysInMonth));

      for (let d = 0; d < trainEnd; d++) {
        if (locked[i][d]) continue;
        const canWork = canPlaceShiftAtDay(p, row, preRow, d, 'A.', cal, daysInMonth, R);
        // 檢查剛休了幾天純 O，避免連休 3 天
        let curO = 0;
        for (let k = d - 1; k >= 0 && row[k] === 'O'; k--) curO++;
        let curW = 0;
        for (let k = d - 1; k >= 0 && R.isWork(row[k]); k--) curW++;

        const daysLeft = trainEnd - d;
        const needOff = wantOff - offCount;
        const adjR1 = (d > 0 && row[d - 1] === 'R1') || (d + 1 < daysInMonth && row[d + 1] === 'R1');
        const mustWork = canWork && (adjR1 || curO >= 2 || (curW === 1 && needOff < daysLeft));
        const preferOff = !adjR1 && needOff > 0 && (curW >= 3 || (needOff / daysLeft) > 0.36);

        if (canWork && (mustWork || !preferOff)) {
          row[d] = 'A.';
        } else {
          row[d] = 'O';
          offCount++;
        }
        if (!p.isTrainee) locked[i][d] = true; // 半月跟班區間排完後鎖定，後半月加入正式 A 班
      }
    }

    // 1.5 行政班人員（isAdmin，例如最上方第1位）：平日預設排 A.（不吃正式 A 班名額），假日休 O，僅在正式 A 班缺人或缺 Leader 時才補位
    for (let i = 0; i < staff.length; i++) {
      const p = staff[i];
      if (!p.isAdmin) continue;
      const row = grid[i];
      const preRow = (preGrid && preGrid[i] ? preGrid[i] : p.preShifts || []).map(R.normalizeShift);
      let offCount = row.filter(R.isOff).length;
      const wantOff = baseOff - 1;
      for (let d = 0; d < daysInMonth; d++) {
        if (locked[i][d]) continue;
        const canA = canPlaceShiftAtDay(p, row, preRow, d, 'A.', cal, daysInMonth, R);
        const isHol = holidaySet.has(d + 1);
        const adjR1 = (d > 0 && row[d - 1] === 'R1') || (d + 1 < daysInMonth && row[d + 1] === 'R1');
        let curO = 0;
        for (let k = d - 1; k >= 0 && row[k] === 'O'; k--) curO++;
        if (!canA) {
          row[d] = 'O';
          offCount++;
        } else if (isHol && offCount < wantOff && !adjR1 && curO < 2) {
          row[d] = 'O';
          offCount++;
        } else {
          row[d] = 'A.';
        }
      }
    }

    // 2. 逐日、逐班別（A / E / N）貪婪建構（強休假平衡 + 2~4天班配1~2天休節奏）
    for (const grp of groups) {
      const targetNum = targets[grp];
      const memberIndices = [];
      for (let i = 0; i < staff.length; i++) {
        if (staff[i].group === grp && !staff[i].isTrainee && !staff[i].isAdmin) memberIndices.push(i);
      }

      for (let d = 0; d < daysInMonth; d++) {
        let currentWork = 0;
        let currentLeaders = 0;
        for (let i = 0; i < staff.length; i++) {
          if (grid[i][d] === grp) {
            currentWork++;
            if (staff[i].isLeader) currentLeaders++;
          }
        }

        const need = Math.max(0, targetNum - currentWork);
        const candidates = [];

        for (const i of memberIndices) {
          if (locked[i][d]) continue;
          const p = staff[i];
          const preRow = (preGrid && preGrid[i] ? preGrid[i] : p.preShifts || []).map(R.normalizeShift);
          if (!canPlaceShiftAtDay(p, grid[i], preRow, d, grp, cal, daysInMonth, R)) continue;

          let offSoFar = 0, futureR1 = 0, holOffSoFar = 0;
          for (let k = 0; k < d; k++) {
            if (R.isOff(grid[i][k])) {
              offSoFar++;
              if (holidaySet.has(k + 1)) holOffSoFar++;
            }
          }
          for (let k = d + 1; k < daysInMonth; k++) {
            if (grid[i][k] === 'R1') futureR1++;
          }

          // 目前已連上幾天 & 已連休幾天純 O
          let curConsecWork = 0;
          for (let rel = d - 1; rel >= d - 5; rel--) {
            if (R.isWork(R.getShiftAtRelDay(p, grid[i], rel))) curConsecWork++;
            else break;
          }
          let curConsecPureO = 0;
          for (let rel = d - 1; rel >= d - 5; rel--) {
            if (R.getShiftAtRelDay(p, grid[i], rel) === 'O') curConsecPureO++;
            else break;
          }

          // A. 強對稱休假平衡
          const remDays = Math.max(1, daysInMonth - d);
          const projectedOff = offSoFar + futureR1;
          const offDelta = personTargetOff[i] - projectedOff;
          let offScore = 0;
          if (offDelta <= 0) {
            offScore = -120 + (offDelta * 50); // 已休夠/超休 → 強制優先上班
          } else {
            offScore = (offDelta / remDays) * 85;
          }

          // B. 嚴格休假型態與節奏感：
          //    - 除 R1 外不得連休 >= 3 天 O（curConsecPureO >= 2 時強制回班！）
          //    - R1 前後不得排 O（前一天或後一天是 R1 時強制回班！）
          let rhythmScore = 0;
          const prevIsR1 = d > 0 && grid[i][d - 1] === 'R1';
          const nextIsR1 = d + 1 < daysInMonth && grid[i][d + 1] === 'R1';
          if (curConsecPureO >= 2) rhythmScore -= 500;
          if (prevIsR1 || nextIsR1) rhythmScore -= 500;
          if (curConsecWork === 1) rhythmScore -= 24;
          else if (curConsecWork === 2) rhythmScore -= 8;
          else if (curConsecWork >= 3) rhythmScore += 14;

          // C. 四週週期保底休 8 天
          let cycleUrgency = 0;
          for (const cy of cal.cycles) {
            if (!cy.endsInOrBeforeMonth) continue;
            const cEndRel = cy.days[cy.days.length - 1].relDay;
            if (d <= cEndRel) {
              let cyOff = 0, cyFutR1 = 0;
              for (const item of cy.days) {
                if (item.relDay < d) {
                  if (R.isOff(R.getShiftAtRelDay(p, grid[i], item.relDay))) cyOff++;
                } else if (item.relDay > d && item.relDay < daysInMonth) {
                  if (grid[i][item.relDay] === 'R1') cyFutR1++;
                }
              }
              const remCy = cEndRel - d;
              const needCy = Math.max(0, 8 - (cyOff + cyFutR1));
              if (remCy <= needCy) cycleUrgency += 180;
              else if (needCy > 0) cycleUrgency += (needCy / Math.max(1, remCy)) * 32;
            }
          }

          // D. 自然週保底休 1 天
          let weekUrgency = 0;
          for (const wk of cal.weeks) {
            const lastRel = wk.days[wk.days.length - 1].relDay;
            const firstRel = wk.days[0].relDay;
            if (d >= firstRel && d <= lastRel) {
              let wkOff = 0;
              for (const item of wk.days) {
                if (item.relDay < d && R.isOff(R.getShiftAtRelDay(p, grid[i], item.relDay))) wkOff++;
              }
              if (wkOff === 0 && (lastRel - d) <= 1) weekUrgency = 45;
              break;
            }
          }

          // E. 假日公平
          const holScore = holidaySet.has(d + 1) ? (-holOffSoFar * 11) : 0;

          const score = offScore + rhythmScore + cycleUrgency + weekUrgency + holScore + (rand() * 2);
          candidates.push({ idx: i, isLeader: p.isLeader, score });
        }

        candidates.sort((a, b) => a.score - b.score);

        const picked = new Set();
        if (currentLeaders < 1 && need > 0) {
          const bestLeader = candidates.find(c => c.isLeader);
          if (bestLeader) picked.add(bestLeader.idx);
        }
        for (const c of candidates) {
          if (picked.size >= need) break;
          if (!picked.has(c.idx)) picked.add(c.idx);
        }

        for (const i of memberIndices) {
          if (locked[i][d]) continue;
          grid[i][d] = picked.has(i) ? grp : 'O';
        }
      }
    }

    // 3. 修復階段 A：同組內嚴格補滿每日人數 (13/13/8) 與每日 Leader ≥ 1
    for (let pass = 0; pass < 8; pass++) {
      for (const grp of groups) {
        const targetNum = targets[grp];
        const members = [];
        for (let i = 0; i < staff.length; i++) {
          if (staff[i].group === grp && !staff[i].isTrainee) members.push(i);
        }

        for (let d = 0; d < daysInMonth; d++) {
          let cnt = 0, leadCnt = 0;
          for (let i = 0; i < staff.length; i++) {
            if (grid[i][d] === grp) {
              cnt++;
              if (staff[i].isLeader) leadCnt++;
            }
          }

          if (leadCnt < 1) {
            const restLeaders = members.filter(i => staff[i].isLeader && !locked[i][d] && grid[i][d] === 'O');
            const workNonLeaders = members.filter(i => !staff[i].isLeader && !locked[i][d] && grid[i][d] === grp);
            let fixedL = false;
            for (const lIdx of restLeaders) {
              if (fixedL) break;
              const oldL = checkPersonHardPenalty(staff[lIdx], grid[lIdx], cal, daysInMonth, R);
              grid[lIdx][d] = grp;
              if (checkPersonHardPenalty(staff[lIdx], grid[lIdx], cal, daysInMonth, R) <= oldL) {
                for (const wIdx of workNonLeaders) {
                  const oldW = checkPersonHardPenalty(staff[wIdx], grid[wIdx], cal, daysInMonth, R);
                  grid[wIdx][d] = 'O';
                  if (checkPersonHardPenalty(staff[wIdx], grid[wIdx], cal, daysInMonth, R) <= oldW) {
                    leadCnt++;
                    fixedL = true;
                    break;
                  }
                  grid[wIdx][d] = grp;
                }
                if (fixedL) break;
              }
              grid[lIdx][d] = 'O';
            }
          }

          if (cnt >= targetNum) continue;

          const resters = members
            .filter(i => !locked[i][d] && (grid[i][d] === 'O' || (grp === 'A' && staff[i].isAdmin && grid[i][d] === 'A.')))
            .sort((a, b) => (grid[b].filter(R.isOff).length - personTargetOff[b]) - (grid[a].filter(R.isOff).length - personTargetOff[a]));

          for (const i of resters) {
            if (cnt >= targetNum) break;
            const p = staff[i];
            const prevVal = grid[i][d];
            const oldPen = checkPersonHardPenalty(p, grid[i], cal, daysInMonth, R);
            grid[i][d] = grp;
            if (checkPersonHardPenalty(p, grid[i], cal, daysInMonth, R) <= oldPen) {
              cnt++;
              continue;
            }
            if (prevVal === 'A.') { grid[i][d] = 'A.'; continue; }
            let repaired = false;
            for (const offset of [-1, 1, -2, 2, -3, 3, -4, 4]) {
              const d2 = d + offset;
              if (d2 < 0 || d2 >= daysInMonth || locked[i][d2] || grid[i][d2] !== grp) continue;
              if (p.isLeader) {
                let d2Lead = 0;
                for (let k = 0; k < staff.length; k++) if (grid[k][d2] === grp && staff[k].isLeader) d2Lead++;
                if (d2Lead <= 1) continue;
              }
              grid[i][d2] = 'O';
              if (checkPersonHardPenalty(p, grid[i], cal, daysInMonth, R) <= oldPen) {
                for (const j of members) {
                  if (j === i || locked[j][d2] || grid[j][d2] !== 'O') continue;
                  const pj = staff[j];
                  const oldJ = checkPersonHardPenalty(pj, grid[j], cal, daysInMonth, R);
                  grid[j][d2] = grp;
                  if (checkPersonHardPenalty(pj, grid[j], cal, daysInMonth, R) <= oldJ) {
                    repaired = true;
                    cnt++;
                    break;
                  }
                  grid[j][d2] = 'O';
                }
              }
              if (repaired) break;
              grid[i][d2] = grp;
            }
            if (!repaired) grid[i][d] = 'O';
          }
        }
      }
    }

    // 修復階段 A2：僅在同組真的無法排滿時，才允許跨組插花補位
    if (allowCrossGroup) {
      for (const grp of groups) {
        const targetNum = targets[grp];
        for (let d = 0; d < daysInMonth; d++) {
          let cnt = 0;
          for (let i = 0; i < staff.length; i++) if (grid[i][d] === grp) cnt++;
          if (cnt >= targetNum) continue;

          const crossCands = [];
          for (let i = 0; i < staff.length; i++) {
            const p = staff[i];
            if (p.group === grp || p.isTrainee || p.isAdmin) continue;
            if (locked[i][d] || grid[i][d] !== 'O') continue;
            crossCands.push(i);
          }
          crossCands.sort((a, b) => (grid[b].filter(R.isOff).length - personTargetOff[b]) - (grid[a].filter(R.isOff).length - personTargetOff[a]));

          for (const i of crossCands) {
            if (cnt >= targetNum) break;
            const p = staff[i];
            const oldPen = checkPersonHardPenalty(p, grid[i], cal, daysInMonth, R);
            grid[i][d] = grp;
            if (checkPersonHardPenalty(p, grid[i], cal, daysInMonth, R) <= oldPen) {
              cnt++;
            } else {
              grid[i][d] = 'O';
            }
          }
        }
      }
    }

    // 3.5 修復階段 A3：專項消除殘留的「R1 前後排 O」與「連休 >= 3 天純 O」
    for (let pass = 0; pass < 4; pass++) {
      for (const grp of groups) {
        const members = [];
        for (let i = 0; i < staff.length; i++) {
          if (staff[i].group === grp && !staff[i].isTrainee && !staff[i].isAdmin) members.push(i);
        }
        for (const i of members) {
          if (checkPersonHardPenalty(staff[i], grid[i], cal, daysInMonth, R) === 0) continue;
          for (let d = 0; d < daysInMonth; d++) {
            if (locked[i][d] || grid[i][d] !== 'O') continue;
            const prevIsR1 = d > 0 && grid[i][d - 1] === 'R1';
            const nextIsR1 = d + 1 < daysInMonth && grid[i][d + 1] === 'R1';
            let pureO = 0;
            for (let k = d; k >= 0 && grid[i][k] === 'O'; k--) pureO++;
            if (!prevIsR1 && !nextIsR1 && pureO < 3) continue;

            // 找同組另一位在 d 日上班的 j 交換（i 上班、j 休 O）
            for (const j of members) {
              if (j === i || locked[j][d] || grid[j][d] !== grp) continue;
              if (staff[j].isLeader && !staff[i].isLeader) {
                let lc = 0;
                for (let k = 0; k < staff.length; k++) if (grid[k][d] === grp && staff[k].isLeader) lc++;
                if (lc <= 1) continue;
              }
              const oldH = checkPersonHardPenalty(staff[i], grid[i], cal, daysInMonth, R)
                         + checkPersonHardPenalty(staff[j], grid[j], cal, daysInMonth, R);
              grid[i][d] = grp;
              grid[j][d] = 'O';
              const newH = checkPersonHardPenalty(staff[i], grid[i], cal, daysInMonth, R)
                         + checkPersonHardPenalty(staff[j], grid[j], cal, daysInMonth, R);
              if (newH < oldH) {
                break;
              } else {
                grid[i][d] = 'O';
                grid[j][d] = grp;
              }
            }
          }
        }
      }
    }

    // 4. 修復階段 B：精準壓縮休假差距（杜絕放假過多）+ 消除無故連休 3 天純 O
    for (let round = 0; round < 12; round++) {
      let improved = false;
      for (const grp of groups) {
        const members = [];
        for (let i = 0; i < staff.length; i++) {
          const p = staff[i];
          const isFull = (p.activeStartDay || 1) === 1 && (p.activeEndDay || daysInMonth) === daysInMonth;
          if (p.group === grp && !p.isTrainee && !p.isAdmin && isFull) members.push(i);
        }
        if (members.length < 2) continue;

        const offCounts = new Map();
        for (const i of members) offCounts.set(i, grid[i].filter(R.isOff).length);

        const overList = members
          .filter(i => offCounts.get(i) > personTargetOff[i])
          .sort((a, b) => (offCounts.get(b) - personTargetOff[b]) - (offCounts.get(a) - personTargetOff[a]));
        const underList = members
          .filter(i => offCounts.get(i) < personTargetOff[i])
          .sort((a, b) => (offCounts.get(a) - personTargetOff[a]) - (offCounts.get(b) - personTargetOff[b]));

        for (const hi of overList) {
          if (offCounts.get(hi) <= personTargetOff[hi]) continue;
          for (const lo of underList) {
            if (offCounts.get(hi) <= personTargetOff[hi]) break;
            if (offCounts.get(lo) >= personTargetOff[lo]) continue;

            for (let d = 0; d < daysInMonth; d++) {
              if (locked[hi][d] || locked[lo][d]) continue;
              if (grid[hi][d] !== 'O' || grid[lo][d] !== grp) continue;
              if (staff[lo].isLeader && !staff[hi].isLeader) {
                let lc = 0;
                for (let k = 0; k < staff.length; k++) if (grid[k][d] === grp && staff[k].isLeader) lc++;
                if (lc <= 1) continue;
              }
              const oldH = checkPersonHardPenalty(staff[hi], grid[hi], cal, daysInMonth, R)
                         + checkPersonHardPenalty(staff[lo], grid[lo], cal, daysInMonth, R);
              grid[hi][d] = grp;
              grid[lo][d] = 'O';
              const newH = checkPersonHardPenalty(staff[hi], grid[hi], cal, daysInMonth, R)
                         + checkPersonHardPenalty(staff[lo], grid[lo], cal, daysInMonth, R);
              if (newH <= oldH) {
                offCounts.set(hi, offCounts.get(hi) - 1);
                offCounts.set(lo, offCounts.get(lo) + 1);
                improved = true;
                break;
              } else {
                grid[hi][d] = 'O';
                grid[lo][d] = grp;
              }
            }
          }
        }
      }
      if (!improved) break;
    }

    // 5. 修復階段 C：2x2 節奏與假日公平交換（不改變總休假與每日人數，同時消除連休 3 天 O 與碎班）
    for (let iter = 0; iter < 600; iter++) {
      const grp = groups[Math.floor(rand() * groups.length)];
      const members = [];
      for (let i = 0; i < staff.length; i++) {
        if (staff[i].group === grp && !staff[i].isTrainee && !staff[i].isAdmin) members.push(i);
      }
      if (members.length < 2) continue;

      const d1 = Math.floor(rand() * daysInMonth);
      const d2 = Math.floor(rand() * daysInMonth);
      if (d1 === d2) continue;

      const a = members[Math.floor(rand() * members.length)];
      const b = members[Math.floor(rand() * members.length)];
      if (a === b) continue;
      if (locked[a][d1] || locked[a][d2] || locked[b][d1] || locked[b][d2]) continue;
      if (grid[a][d1] !== 'O' || grid[a][d2] !== grp) continue;
      if (grid[b][d1] !== grp || grid[b][d2] !== 'O') continue;

      if (staff[b].isLeader && !staff[a].isLeader) {
        let lc = 0;
        for (let k = 0; k < staff.length; k++) if (grid[k][d1] === grp && staff[k].isLeader) lc++;
        if (lc <= 1) continue;
      }
      if (staff[a].isLeader && !staff[b].isLeader) {
        let lc = 0;
        for (let k = 0; k < staff.length; k++) if (grid[k][d2] === grp && staff[k].isLeader) lc++;
        if (lc <= 1) continue;
      }

      const oldHard = checkPersonHardPenalty(staff[a], grid[a], cal, daysInMonth, R)
                    + checkPersonHardPenalty(staff[b], grid[b], cal, daysInMonth, R);
      const holA = grid[a].filter((c, idx) => R.isOff(c) && holidaySet.has(idx + 1)).length;
      const holB = grid[b].filter((c, idx) => R.isOff(c) && holidaySet.has(idx + 1)).length;
      const oldSoft = calcRhythmPenalty(grid[a], R) + calcRhythmPenalty(grid[b], R)
                    + (holA * holA + holB * holB) * 8;

      grid[a][d1] = grp; grid[a][d2] = 'O';
      grid[b][d1] = 'O'; grid[b][d2] = grp;

      const newHard = checkPersonHardPenalty(staff[a], grid[a], cal, daysInMonth, R)
                    + checkPersonHardPenalty(staff[b], grid[b], cal, daysInMonth, R);
      const newHolA = grid[a].filter((c, idx) => R.isOff(c) && holidaySet.has(idx + 1)).length;
      const newHolB = grid[b].filter((c, idx) => R.isOff(c) && holidaySet.has(idx + 1)).length;
      const newSoft = calcRhythmPenalty(grid[a], R) + calcRhythmPenalty(grid[b], R)
                    + (newHolA * newHolA + newHolB * newHolB) * 8;

      if (newHard > oldHard || (newHard === oldHard && newSoft >= oldSoft)) {
        grid[a][d1] = 'O'; grid[a][d2] = grp;
        grid[b][d1] = grp; grid[b][d2] = 'O';
      }
    }

    // 6. 月底倒數 3 天成對提前轉班（在不破壞任何人數、Leader 與轉班規則下，幫下月換班者提前轉班）
    const transStart = Math.max(0, daysInMonth - 3);
    for (let d = daysInMonth - 1; d >= transStart; d--) {
      // 收集當天正在上自己原組班別、且下個月要轉去別組的候選人
      const movers = [];
      for (let i = 0; i < staff.length; i++) {
        const p = staff[i];
        if (p.isTrainee || p.isAdmin || locked[i][d]) continue;
        if (!p.nextShift || p.nextShift === p.group) continue;
        if (grid[i][d] !== p.group) continue;
        // 保護 E/N 至少 15 天
        if (p.group === 'E' && grid[i].filter(c => c === 'E').length <= 15) continue;
        if (p.group === 'N' && grid[i].filter(c => c === 'N').length <= 15) continue;
        // 保護 Leader（若為該班當天唯一 Leader 則不轉）
        if (p.isLeader) {
          let lc = 0;
          for (let k = 0; k < staff.length; k++) if (grid[k][d] === p.group && staff[k].isLeader) lc++;
          if (lc <= 1) continue;
        }
        movers.push(i);
      }

      const used = new Set();
      // 6a. 兩兩對換（例如 A→E 與 E→A）
      for (let x = 0; x < movers.length; x++) {
        const i = movers[x];
        if (used.has(i)) continue;
        for (let y = x + 1; y < movers.length; y++) {
          const j = movers[y];
          if (used.has(j)) continue;
          if (staff[i].nextShift === staff[j].group && staff[j].nextShift === staff[i].group) {
            const oldH = checkPersonHardPenalty(staff[i], grid[i], cal, daysInMonth, R)
                       + checkPersonHardPenalty(staff[j], grid[j], cal, daysInMonth, R);
            grid[i][d] = staff[i].nextShift;
            grid[j][d] = staff[j].nextShift;
            const newH = checkPersonHardPenalty(staff[i], grid[i], cal, daysInMonth, R)
                       + checkPersonHardPenalty(staff[j], grid[j], cal, daysInMonth, R);
            if (newH <= oldH) {
              used.add(i); used.add(j);
              break;
            } else {
              grid[i][d] = staff[i].group;
              grid[j][d] = staff[j].group;
            }
          }
        }
      }

      // 6b. 三角輪轉（例如 A→E、E→N、N→A）
      for (let x = 0; x < movers.length; x++) {
        const i = movers[x];
        if (used.has(i)) continue;
        for (let y = 0; y < movers.length; y++) {
          const j = movers[y];
          if (j === i || used.has(j) || staff[i].nextShift !== staff[j].group) continue;
          for (let z = 0; z < movers.length; z++) {
            const k = movers[z];
            if (k === i || k === j || used.has(k)) continue;
            if (staff[j].nextShift === staff[k].group && staff[k].nextShift === staff[i].group) {
              const oldH = checkPersonHardPenalty(staff[i], grid[i], cal, daysInMonth, R)
                         + checkPersonHardPenalty(staff[j], grid[j], cal, daysInMonth, R)
                         + checkPersonHardPenalty(staff[k], grid[k], cal, daysInMonth, R);
              grid[i][d] = staff[i].nextShift;
              grid[j][d] = staff[j].nextShift;
              grid[k][d] = staff[k].nextShift;
              const newH = checkPersonHardPenalty(staff[i], grid[i], cal, daysInMonth, R)
                         + checkPersonHardPenalty(staff[j], grid[j], cal, daysInMonth, R)
                         + checkPersonHardPenalty(staff[k], grid[k], cal, daysInMonth, R);
              if (newH <= oldH) {
                used.add(i); used.add(j); used.add(k);
                break;
              } else {
                grid[i][d] = staff[i].group;
                grid[j][d] = staff[j].group;
                grid[k][d] = staff[k].group;
              }
            }
          }
          if (used.has(i)) break;
        }
      }
    }

    return grid;
  }

  function autoSchedule(state, options) {
    const R = global.NurseRules;
    const opts = Object.assign({ attempts: 10, allowCrossGroup: true }, options || {});
    let bestGrid = null;
    let bestScore = Infinity;
    let bestEval = null;

    for (let k = 0; k < opts.attempts; k++) {
      const candidateGrid = runSingleAttempt(state, opts, 10007 * (k + 1) + (Date.now() % 997));
      const evalRes = R.evaluateSchedule(Object.assign({}, state, { grid: candidateGrid }));

      let offVarPenalty = 0;
      let rhythmTotal = 0;
      let crossTotal = 0;
      for (let i = 0; i < evalRes.staffStats.length; i++) {
        const st = evalRes.staffStats[i];
        if (st.isShortOff) offVarPenalty += 600;
        if (st.isOverOff) offVarPenalty += 600 * (st.offTotal - st.maxOffGoal);
        crossTotal += st.crossGroupDays;
        rhythmTotal += calcRhythmPenalty(candidateGrid[i], R);
      }

      const holSpread = evalRes.summary.maxHolidayOff - evalRes.summary.minHolidayOff;
      const totalScore = evalRes.summary.errorCount * 100000
                       + offVarPenalty
                       + crossTotal * 400
                       + evalRes.summary.warnCount * 300
                       + rhythmTotal * 4
                       + holSpread * 25;

      if (totalScore < bestScore) {
        bestScore = totalScore;
        bestGrid = candidateGrid;
        bestEval = evalRes;
      }
      if (evalRes.summary.errorCount === 0 && offVarPenalty === 0 && crossTotal === 0 && rhythmTotal < 40) {
        break;
      }
    }

    return {
      grid: bestGrid,
      evaluation: bestEval
    };
  }

  global.NurseScheduler = {
    autoSchedule
  };
})(window);
