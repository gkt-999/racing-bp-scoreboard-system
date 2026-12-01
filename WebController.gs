function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('電競賽事實時 BP 系統')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getMatchState(playerId, targetRound) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cleanPlayer = String(playerId || '').trim();
    if (!cleanPlayer) {
      return { status: 'ERROR', message: '網址缺少選手識別參數 (?id=選手名稱)' };
    }

    const scheduleSheet = ss.getSheetByName('Schedule_Map');
    const schedData = scheduleSheet.getDataRange().getValues();
    const roundsSet = new Set();
    let activeRound = String(targetRound || '').trim();

    schedData.forEach(function(row, idx) {
      if (idx === 0) return;
      const rName = String(row.at(0) || '').trim();
      if (rName) roundsSet.add(rName);
    });

    const allRounds = Array.from(roundsSet);
    if (!activeRound && allRounds.length > 0) {
      activeRound = allRounds.at(0);
    }

    let matchInfo = null;
    const seatLetters = 'A,B,C,D'.split(',');

    for (let i = 1; i < schedData.length; i++) {
      const row = schedData.at(i);
      const rName = String(row.at(0) || '').trim();
      const mId = String(row.at(1) || '').trim();
      if (rName !== activeRound) continue;

      for (let s = 0; s < 4; s++) {
        const pName = String(row.at(s + 2) || '').trim();
        if (pName === cleanPlayer) {
          const playersList = new Array();
          for (let k = 0; k < 4; k++) {
            playersList.push({
              seat: seatLetters.at(k),
              name: String(row.at(k + 2) || '').trim()
            });
          }
          matchInfo = {
            round: activeRound,
            matchId: mId,
            mySeat: seatLetters.at(s),
            players: playersList
          };
          break;
        }
      }
      if (matchInfo) break;
    }

    if (!matchInfo) {
      return {
        status: 'NO_MATCH',
        rounds: allRounds,
        currentRound: activeRound,
        message: '選手 [' + cleanPlayer + '] 在輪次 ' + activeRound + ' 尚無賽程資料'
      };
    }

    const matchCfg = getMatchScheduleConfig(ss, matchInfo.round, matchInfo.matchId);
    const rules = parseRuleEngine(ss, matchCfg.gameMode, matchCfg.maxGames);
    const personalFileId = getPlayerFileId(ss, cleanPlayer);
    if (!personalFileId) {
      return { status: 'ERROR', message: '找不到選手 [' + cleanPlayer + '] 的個人表，請確認中控台已執行生成！' };
    }

    const pSheet = SpreadsheetApp.openById(personalFileId).getSheetByName('BP_Record');
    const recordedRound = String(pSheet.getRange('H1').getValue() || '').trim();
    const recordedMatch = String(pSheet.getRange('H2').getValue() || '').trim();

    if (recordedRound !== matchInfo.round || recordedMatch !== matchInfo.matchId) {
      pSheet.getRange('B2:E60').clearContent();
      pSheet.getRange('H1').setValue(matchInfo.round);
      pSheet.getRange('H2').setValue(matchInfo.matchId);
      pSheet.getRange('H3').setValue(matchInfo.mySeat);
      restoreHistoryFromScoreboard(ss, pSheet, matchInfo, rules, matchCfg);
    }

    // 從外部記分板抓取首圖文字與四位選手肉眼分數
    const sbMeta = getScoreboardMeta(ss, matchInfo, matchCfg);


    const recordValues = pSheet.getRange(2, 2, rules.steps.length, 4).getValues();
    // 疊加全體共用的高速記憶體快取（實現 0.1 秒跨視窗即時同步，不等試算表落盤）
    const fastCache = CacheService.getScriptCache();
    const fastCacheKey = 'FAST_BP_' + matchInfo.round + '_' + matchInfo.matchId;
    const fastCacheRaw = fastCache.get(fastCacheKey);
    if (fastCacheRaw) {
      const fastRecords = JSON.parse(fastCacheRaw);
      Object.keys(fastRecords).forEach(function(cellKey) {
        const parts = cellKey.split('_');
        const rIdx = Number(parts.at(0));
        const cIdx = Number(parts.at(1));
        const cachedVal = fastRecords.valueOf()[cellKey];
        if (rIdx >= 0 && rIdx < recordValues.length && cIdx >= 0 && cIdx < 4 && cachedVal !== '') {
          recordValues.at(rIdx).splice(cIdx, 1, cachedVal);
        }
      });
    }

    const mapDynamicState = new Map();
    rules.poolAWithState.forEach(function(item) {
      mapDynamicState.set(item.name, item.isInitiallyAvailable ? 'AVAILABLE' : 'LOCKED');
    });

    // 將記分板上的預設首圖標記為已使用 (CONSUMED)，確保後續不會重複禁選
    sbMeta.presetMaps.forEach(function(pMapName) {
      if (pMapName !== '') mapDynamicState.set(pMapName, 'CONSUMED');
    });

    const triggeredMinesSet = new Set();
    let currentStepObj = null;
    const renderedSteps = new Array();
    let runnerUpOccurrenceCount = 0;

    rules.steps.forEach(function(stepRule, rIdx) {
      const rowRecord = recordValues.at(rIdx);
      let isRunnerUpStep = false;
      for (let cIdx = 0; cIdx < 4; cIdx++) {
        if (stepRule.actions.at(cIdx) === '上局第二名選圖') {
          isRunnerUpStep = true;
          break;
        }
      }

      let resolvedRunnerUpSeat = '';
      if (isRunnerUpStep) {
        for (let cIdx = 0; cIdx < 4; cIdx++) {
          if (String(rowRecord.at(cIdx) || '').trim() !== '') {
            resolvedRunnerUpSeat = seatLetters.at(cIdx);
            break;
          }
        }
          runnerUpOccurrenceCount++;
        if (!resolvedRunnerUpSeat) {
          resolvedRunnerUpSeat = getSpecificGameRunnerUpSeat(ss, matchInfo, runnerUpOccurrenceCount);
        }

      }

      const effectiveActions = new Array('', '', '', '');
      if (isRunnerUpStep) {
        if (resolvedRunnerUpSeat !== '') {
          const targetIdx = seatLetters.indexOf(resolvedRunnerUpSeat);
          if (targetIdx !== -1) effectiveActions.splice(targetIdx, 1, '上局第二名選圖');
        }
      } else {
        for (let cIdx = 0; cIdx < 4; cIdx++) {
          effectiveActions.splice(cIdx, 1, stepRule.actions.at(cIdx));
        }
      }

      let stepIsComplete = true;
      let isMineStep = false;
      const cellStates = new Array();
      const normalConsumedItems = new Array();
      const mineStepCounts = new Map();

      if (isRunnerUpStep && resolvedRunnerUpSeat === '') {
        stepIsComplete = false;
      }

      for (let cIdx = 0; cIdx < 4; cIdx++) {
        const actionName = effectiveActions.at(cIdx);
        const val = String(rowRecord.at(cIdx) || '').trim();
        const playerObj = matchInfo.players.at(cIdx);

        if (actionName !== '' && playerObj.name !== '') {
          const actCfg = rules.actionMap.get(actionName);
          if (actCfg && actCfg.uniqueMode === 'STEP_MINE') {
            isMineStep = true;
          }

          if (val === '') {
            stepIsComplete = false;
          } else if (actCfg) {
            if (actCfg.uniqueMode === 'TRUE') {
              val.split(' / ').forEach(function(singleItem) {
                const cleanItem = singleItem.trim();
                if (cleanItem !== '') normalConsumedItems.push(cleanItem);
              });
            } else if (actCfg.uniqueMode === 'STEP_MINE') {
              val.split(' / ').forEach(function(singleItem) {
                const cleanItem = singleItem.trim();
                if (cleanItem !== '') {
                  const prevCount = mineStepCounts.get(cleanItem) || 0;
                  mineStepCounts.set(cleanItem, prevCount + 1);
                }
              });
            }
          }
        }
      }
      const bannedInThisStep = new Array();
      const unlockedInThisStep = new Array();

      if (stepIsComplete) {
        normalConsumedItems.forEach(function(item) {
          mapDynamicState.set(item, 'CONSUMED');
        });

        if (isMineStep) {
          mineStepCounts.forEach(function(count, mapName) {
            const prevStatus = mapDynamicState.get(mapName) || 'AVAILABLE';
            if (prevStatus === 'AVAILABLE') {
              if (count === 1) {
                mapDynamicState.set(mapName, 'LOCKED');
                bannedInThisStep.push(mapName);
              } else if (count >= 2) {
                triggeredMinesSet.add(mapName);
              }
            } else if (prevStatus === 'LOCKED') {
              if (count === 1) {
                mapDynamicState.set(mapName, 'AVAILABLE');
                unlockedInThisStep.push(mapName);
              } else if (count >= 2) {
                mapDynamicState.set(mapName, 'AVAILABLE');
                unlockedInThisStep.push(mapName);
                triggeredMinesSet.add(mapName);
              }
            }
          });
        }
      }

      // 記錄登入者本人在這一步的私密選擇（用於地雷步驟掀牌後僅自己可見）
      const mySeatIdxForStep = seatLetters.indexOf(matchInfo.mySeat);
      const myPrivateChoice = (mySeatIdxForStep !== -1) ? String(rowRecord.at(mySeatIdxForStep) || '').trim() : '';

      for (let cIdx = 0; cIdx < 4; cIdx++) {
        const actionName = effectiveActions.at(cIdx);
        const rawVal = String(rowRecord.at(cIdx) || '').trim();
        const seatCode = seatLetters.at(cIdx);
        const actCfg = rules.actionMap.get(actionName) || { uiStyle: 'NONE', revealMode: 'IMMEDIATE', selectCount: 1 };

        let displayVal = rawVal;
        let isMasked = false;
        let isCandidateMine = false;

        if (!stepIsComplete && actCfg.revealMode === 'STEP_COMPLETE' && seatCode !== matchInfo.mySeat && rawVal !== '') {
          displayVal = '🔒 已鎖定';
          isMasked = true;
        }

        if (stepIsComplete && actCfg.uiStyle === 'PICK' && rawVal !== '') {
          if (triggeredMinesSet.has(rawVal)) {
            isCandidateMine = true;
          }
        }

        cellStates.push({
          seat: seatCode,
          action: actionName,
          uiStyle: actCfg.uiStyle,
          value: displayVal,
          isMasked: isMasked,
          isFilled: rawVal !== '',
          isCandidateMine: isCandidateMine,
          isMineExploded: false
        });
      }

      if (!stepIsComplete && !currentStepObj) {
        currentStepObj = {
          stepNumber: stepRule.stepNumber,
          rowIndex: rIdx,
          isWaitingScoreboard: (isRunnerUpStep && resolvedRunnerUpSeat === ''),
          cells: cellStates
        };
      }

      renderedSteps.push({
        stepNumber: stepRule.stepNumber,
        isComplete: stepIsComplete,
        isAnonymousMineStep: isMineStep,
        bannedList: bannedInThisStep,
        unlockedList: unlockedInThisStep,
        myPrivateChoice: myPrivateChoice,
        cells: cellStates
      });
    });

    for (let sIdx = 0; sIdx < renderedSteps.length; sIdx++) {
      const st = renderedSteps.at(sIdx);
      let hasCandidate = false;
      st.cells.forEach(function(c) { if (c.isCandidateMine) hasCandidate = true; });
      if (!hasCandidate) continue;

      let nextVehicleStepComplete = false;
      for (let nextIdx = sIdx + 1; nextIdx < renderedSteps.length; nextIdx++) {
        const nextSt = renderedSteps.at(nextIdx);
        const isVehStep = nextSt.cells.some(function(c) { return c.uiStyle === 'VEHICLE'; });
        if (isVehStep) {
          nextVehicleStepComplete = nextSt.isComplete;
          break;
        }
      }

      if (nextVehicleStepComplete) {
        st.cells.forEach(function(c) {
          if (c.isCandidateMine) c.isMineExploded = true;
        });
      }
    }

    let canOperate = false;
    let activeActionName = '';
    let selectCount = 1;
    let availableOptions = new Array();

    if (currentStepObj && !currentStepObj.isWaitingScoreboard) {
      const mySeatIndex = seatLetters.indexOf(matchInfo.mySeat);
      const myCell = currentStepObj.cells.at(mySeatIndex);

      if (myCell.action !== '' && !myCell.isFilled) {
        canOperate = true;
        activeActionName = myCell.action;
        const actCfg = rules.actionMap.get(activeActionName);
        if (actCfg) {
          selectCount = actCfg.selectCount || 1;
          if (actCfg.poolColumn === 'A') {
            if (actCfg.uniqueMode === 'STEP_MINE') {
              rules.poolAWithState.forEach(function(item) {
                if (mapDynamicState.get(item.name) !== 'CONSUMED') {
                  availableOptions.push(item.name);
                }
              });
            } else {
              rules.poolAWithState.forEach(function(item) {
                if (mapDynamicState.get(item.name) === 'AVAILABLE') {
                  availableOptions.push(item.name);
                }
              });
            }
          } else {
            availableOptions = rules.poolVehicles;
          }
        }
      }
    }
    // 突圍賽專屬規則：選車次數/解鎖條件過濾，以及地雷圖使用鑽A懲罰警示標記
    if (matchCfg.gameMode === '突圍賽') {
   const explodedMineSet = new Set();
   renderedSteps.forEach(function(st) {
     st.cells.forEach(function(c) {
       if (c.isMineExploded && c.value !== '') explodedMineSet.add(c.value);
     });
   });
      const mySeatIdx = 'A,B,C,D'.split(',').indexOf(matchInfo.mySeat);
      let usedDiamondA = 0;
      let usedCarB = 0;
      let vehicleRoundCounter = 0;

      // 依序對應每一局的地圖是否為「已引爆的地雷圖」
      const gameMapExplodedList = new Array();
      if (sbMeta.presetMaps && sbMeta.presetMaps.length > 0) {
        sbMeta.presetMaps.forEach(function(pm) {
          gameMapExplodedList.push(explodedMineSet.has(pm));
        });
      }

      renderedSteps.forEach(function(stOut) {
        let stepIsPick = false;
        let stepPickedMap = '';
        let stepHasVehicle = false;

        stOut.cells.forEach(function(cObj) {
          if (cObj.uiStyle === 'PICK') {
            stepIsPick = true;
            if (cObj.isFilled) stepPickedMap = cObj.value;
          }
          if (cObj.uiStyle === 'VEHICLE') {
            stepHasVehicle = true;
          }
        });

        if (stepIsPick) {
          gameMapExplodedList.push(stepPickedMap !== '' && explodedMineSet.has(stepPickedMap));
        }

        if (stepHasVehicle) {
          const isCurGameExploded = (vehicleRoundCounter < gameMapExplodedList.length)
            ? gameMapExplodedList.at(vehicleRoundCounter)
            : false;

          stOut.cells.forEach(function(cObj, idx) {
            if (cObj.uiStyle === 'VEHICLE' && cObj.isFilled) {
              if (idx === mySeatIdx) {
                if (cObj.value === '鑽A') usedDiamondA++;
                if (cObj.value === 'B車') usedCarB++;
              }
              if (cObj.value === '鑽A' && isCurGameExploded) {
                cObj.isMineDiamondPenalty = true;
              }
            }
          });
          vehicleRoundCounter++;
        }
      });

      // 若當前操作為「選擇車輛」，套用鑽A與B車的動態顯示過濾
      if (canOperate && activeActionName !== '') {
        const curActCfg = rules.actionMap.get(activeActionName);
        if (curActCfg && curActCfg.uiStyle === 'VEHICLE') {
          const activeScores = new Array();
          const seatKeys = 'A,B,C,D'.split(',');
          for (let s = 0; s < 4; s++) {
            if (matchInfo.players.at(s).name !== '') {
              const sc = parseFloat(sbMeta.scores.valueOf()[seatKeys.at(s)]);
              activeScores.push(isNaN(sc) ? 0 : sc);
            }
          }
          const myCurScore = parseFloat(sbMeta.scores.valueOf()[matchInfo.mySeat]) || 0;
          const minScore = activeScores.length > 0 ? Math.min.apply(null, activeScores) : 0;
          const maxScore = activeScores.length > 0 ? Math.max.apply(null, activeScores) : 0;

          const isLastPlace = (maxScore > minScore && myCurScore === minScore);
          const isMatchPoint = (myCurScore >= 3 && myCurScore < 4);
          const canUseDiamondA = (usedDiamondA < 2) && (isLastPlace || isMatchPoint);
          const canUseCarB = (usedCarB < 1);

          availableOptions = availableOptions.filter(function(opt) {
            if (opt === '鑽A') return canUseDiamondA;
            if (opt === 'B車') return canUseCarB;
            return true;
          });
        }
      }
    }
    return {
      status: 'OK',
      rounds: allRounds,
      matchInfo: matchInfo,
      presetMaps: sbMeta.presetMaps,
      scores: sbMeta.scores,
      steps: renderedSteps,
      currentStep: currentStepObj ? currentStepObj.stepNumber : 'FINISHED',
      isWaitingScoreboard: currentStepObj ? currentStepObj.isWaitingScoreboard : false,
      canOperate: canOperate,
      activeAction: activeActionName,
      selectCount: selectCount,
      options: availableOptions
    };
  } catch (err) {
    return { status: 'ERROR', message: '後台執行錯誤：' + err.message };
  }
}
function submitPlayerChoice(playerId, targetRound, stepNumber, choiceValue) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: '系統正忙於處理其他選手操作，請再點擊一次送出！' };
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const state = getMatchState(playerId, targetRound);

    if (state.status !== 'OK') return { success: false, message: state.message };
    if (!state.canOperate || Number(state.currentStep) !== Number(stepNumber)) {
      return { success: false, message: '目前非您的操作回合，或該步驟已完成！' };
    }

    const cleanChoice = String(choiceValue || '').trim();
    const chosenItems = cleanChoice.split(' / ').map(function(s) { return s.trim(); }).filter(function(s) { return s !== ''; });

    if (chosenItems.length !== state.selectCount) {
      return { success: false, message: '本步驟需要選擇 ' + state.selectCount + ' 個項目！' };
    }
    if (new Set(chosenItems).size !== chosenItems.length) {
      return { success: false, message: '您選擇的兩個項目不能相同，請重新選擇！' };
    }
    for (let i = 0; i < chosenItems.length; i++) {
      if (!state.options.includes(chosenItems.at(i))) {
        return { success: false, message: '選項 [' + chosenItems.at(i) + '] 無效或已被使用！' };
      }
    }

    const seatLetters = 'A,B,C,D'.split(',');
    const rIdx = Number(stepNumber) - 1;
    const cIdx = seatLetters.indexOf(state.matchInfo.mySeat);

    // 1. 極速寫入共用記憶體快取 (耗時 < 0.05 秒，四位選手立刻看得到)
    const fastCache = CacheService.getScriptCache();
    const fastCacheKey = 'FAST_BP_' + state.matchInfo.round + '_' + state.matchInfo.matchId;
    const existingRaw = fastCache.get(fastCacheKey);
    const entriesList = existingRaw ? Object.entries(JSON.parse(existingRaw)) : new Array();
    const cellTag = rIdx + '_' + cIdx;
    let updated = false;
    for (let j = 0; j < entriesList.length; j++) {
      if (entriesList.at(j).at(0) === cellTag) {
        entriesList.at(j).splice(1, 1, cleanChoice);
        updated = true;
        break;
      }
    }
    if (!updated) {
      entriesList.push(new Array(cellTag, cleanChoice));
    }
    fastCache.put(fastCacheKey, JSON.stringify(Object.fromEntries(entriesList)), 21600);

    // 2. 將開啟 4 份個人表與記分板同步的工作丟進背景佇列慢慢執行
    const props = PropertiesService.getScriptProperties();
    const taskId = 'WRITE_TASK_' + Date.now() + '_' + Math.floor(Math.random() * 10000);
    props.setProperty(taskId, JSON.stringify({
      round: state.matchInfo.round,
      matchId: state.matchInfo.matchId,
      players: state.matchInfo.players,
      stepNumber: Number(stepNumber),
      seatIdx: cIdx,
      choice: cleanChoice
    }));

    const triggers = ScriptApp.getProjectTriggers();
    const hasWorker = triggers.some(function(t) { return t.getHandlerFunction() === 'processBackgroundSheetWrites'; });
    if (!hasWorker) {
      ScriptApp.newTrigger('processBackgroundSheetWrites').timeBased().after(100).create();
    }

    return { success: true, message: '已送出選擇：' + cleanChoice };
  } finally {
    lock.releaseLock();
  }
}
function processBackgroundSheetWrites() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === 'processBackgroundSheetWrites') ScriptApp.deleteTrigger(t);
  });

  const props = PropertiesService.getScriptProperties();
  const allProps = props.getProperties();
  const keys = Object.keys(allProps).filter(function(k) { return k.indexOf('WRITE_TASK_') === 0; });
  if (keys.length === 0) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const matchesToSync = new Map();

  keys.sort().forEach(function(k) {
    try {
      const task = JSON.parse(allProps.valueOf()[k]);
      props.deleteProperty(k);

      const targetRow = task.stepNumber + 1;
      const targetCol = task.seatIdx + 2;
      task.players.forEach(function(pObj) {
        if (pObj.name !== '') {
          const fId = getPlayerFileId(ss, pObj.name);
          if (fId) {
            const pSheet = SpreadsheetApp.openById(fId).getSheetByName('BP_Record');
            pSheet.getRange(targetRow, targetCol).setValue(task.choice);
          }
        }
      });

      matchesToSync.set(task.round + '||' + task.matchId, { round: task.round, matchId: task.matchId, stepNumber: task.stepNumber });
    } catch (e) {
      Logger.log('背景寫入異常 (' + k + '): ' + e.message);
    }
  });

  matchesToSync.forEach(function(mInfo) {
    syncMatchToScoreboard(ss, mInfo.round, mInfo.matchId);
    const playersList = getPlayersByMatch(ss, mInfo.round, mInfo.matchId);
    if (playersList.length > 0) {
      logTriggeredMinesToAdmin(ss, { round: mInfo.round, matchId: mInfo.matchId, players: playersList }, mInfo.stepNumber);
    }
  });
}

function getPlayersByMatch(ss, roundName, matchId) {
  const data = ss.getSheetByName('Schedule_Map').getDataRange().getValues();
  const seats = 'A,B,C,D'.split(',');
  for (let i = 1; i < data.length; i++) {
    const row = data.at(i);
    if (String(row.at(0) || '').trim() === roundName && String(row.at(1) || '').trim() === matchId) {
      return seats.map(function(s, idx) { return { seat: s, name: String(row.at(idx + 2) || '').trim() }; });
    }
  }
  return new Array();
}

/**
 * 精準讀取外部記分板「指定第 targetGameIndex 局」的全員成績與讓秒數，計算等效時間第二名席位
 * 防呆：必須該指定局數的所有有參賽玩家都已填入有效時間，才回傳第二名；否則回傳空字串等待結算
 */
function getSpecificGameRunnerUpSeat(ss, matchInfo, targetGameIndex) {
  const matchCfg = getMatchScheduleConfig(ss, matchInfo.round, matchInfo.matchId);
  const sbSheet = openTargetScoreboardSheet(matchCfg);
  if (!sbSheet) return '';

  const colBValues = sbSheet.getRange(1, 2, sbSheet.getLastRow(), 1).getDisplayValues();
  let anchorRow = -1;
  for (let r = 0; r < colBValues.length; r++) {
    if (String(colBValues.at(r).at(0) || '').trim().toLowerCase() === matchInfo.matchId.toLowerCase()) {
      anchorRow = r + 1;
      break;
    }
  }
  if (anchorRow === -1) return '';

  const banOffset = countScoreboardBanCols(sbSheet, anchorRow);
  const firstGameCol = 4 + banOffset;
  const targetTimeCol = firstGameCol + (targetGameIndex - 1) * 3;
  const targetHandicapCol = targetTimeCol + 2;

  const maxCols = sbSheet.getLastColumn();
  const timeColIdx = (firstGameCol + (targetGameIndex - 1) * 3) - 1;
  const handicapColIdx = ((firstGameCol + 2) + (targetGameIndex - 1) * 3) - 1;
  if (timeColIdx >= maxCols) return '';


  const blockVals = sbSheet.getRange(anchorRow + 1, 1, 4, maxCols).getDisplayValues();
  const seatLetters = 'A,B,C,D'.split(',');
  let activePlayerCount = 0;
  const gameResults = new Array();

  for (let s = 0; s < 4; s++) {
    const pObj = matchInfo.players.at(s);
    if (pObj.name === '') continue;
    activePlayerCount++;

    const rawTime = String(blockVals.at(s).at(timeColIdx) || '').trim();
    const rawHandicap = (handicapColIdx < maxCols) ? String(blockVals.at(s).at(handicapColIdx) || '').trim() : '0';

    if (rawTime === '' || rawTime.indexOf(':') === -1) {
      return ''; // 只要有任何一位參賽者尚未填入時間，立刻回傳空字串等待結算
    }

    const parsedSec = parseRaceTimeToSeconds(rawTime);
    if (isNaN(parsedSec)) return '';

    const handicapSec = parseFloat(rawHandicap);
    const effectiveSec = parsedSec + (isNaN(handicapSec) ? 0 : handicapSec);
    gameResults.push({ seat: seatLetters.at(s), effectiveSec: effectiveSec });
  }

  if (activePlayerCount >= 2 && gameResults.length === activePlayerCount) {
    gameResults.sort(function(a, b) { return a.effectiveSec - b.effectiveSec; });
    return gameResults.at(1).seat;
  }
  return '';
}

function parseRaceTimeToSeconds(timeStr) {
  const parts = String(timeStr).trim().split(':');
  if (parts.length !== 3) return NaN;
  const mins = Number(parts.at(0));
  const secs = Number(parts.at(1));
  const msStr = String(parts.at(2)).trim();
  const msVal = Number(msStr);
  if (isNaN(mins) || isNaN(secs) || isNaN(msVal)) return NaN;
  const divisor = (msStr.length >= 3) ? 1000 : 100;
  return (mins * 60) + secs + (msVal / divisor);
}

function logTriggeredMinesToAdmin(ss, matchInfo, stepNumber) {
  const mineSheet = ss.getSheetByName('Mine_Logs');
  if (!mineSheet) return;
  const firstPlayer = matchInfo.players.find(function(p) { return p.name !== ''; });
  if (!firstPlayer) return;
  const fId = getPlayerFileId(ss, firstPlayer.name);
  if (!fId) return;

  const pSheet = SpreadsheetApp.openById(fId).getSheetByName('BP_Record');
  const rowVals = pSheet.getRange(Number(stepNumber) + 1, 2, 1, 4).getValues().at(0);
  const countMap = new Map();
  rowVals.forEach(function(cellVal) {
    String(cellVal || '').split(' / ').forEach(function(item) {
      const clean = item.trim();
      if (clean !== '') countMap.set(clean, (countMap.get(clean) || 0) + 1);
    });
  });

  const explodedList = new Array();
  countMap.forEach(function(cnt, mapName) {
    if (cnt >= 2) explodedList.push(mapName + ' (重複' + cnt + '次)');
  });

  const logText = explodedList.length > 0 ? explodedList.join(', ') : '無任何重複';
  const timestamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
  mineSheet.appendRow(new Array(timestamp, matchInfo.round, matchInfo.matchId, '步驟 ' + stepNumber, logText));
}

function parseRuleEngine(ss, gameMode, maxGames) {
  const modeKey = String(gameMode || '突圍賽').trim();
  const limitGames = Number(maxGames) || 15;
  const cacheKey = 'BP_RULE_ENGINE_' + modeKey + '_' + limitGames;

  const cache = CacheService.getScriptCache();
  const cachedJson = cache.get(cacheKey);
  if (cachedJson) {
    const parsed = JSON.parse(cachedJson);
    const actionMap = new Map();
    parsed.actionsList.forEach(function(item) { actionMap.set(item.name, item.cfg); });
    return { actionMap: actionMap, poolAWithState: parsed.poolAWithState, poolVehicles: parsed.poolVehicles, steps: parsed.steps };
  }

  const actSheet = ss.getSheetByName('Action_Config');
  const actCols = Math.max(actSheet.getLastColumn(), 6);
  const actValues = actSheet.getRange(2, 1, actSheet.getLastRow() - 1, actCols).getValues();
  const actionMap = new Map();
  const actionsList = new Array();

  actValues.forEach(function(row) {
    const name = String(row.at(0) || '').trim();
    if (name !== '') {
      const countVal = Number(row.at(5));
      const cfgObj = {
        poolColumn: String(row.at(1) || '').trim().toUpperCase(),
        uniqueMode: String(row.at(2) || 'FALSE').trim().toUpperCase(),
        revealMode: String(row.at(3) || 'IMMEDIATE').trim().toUpperCase(),
        uiStyle: String(row.at(4) || 'DEFAULT').trim().toUpperCase(),
        selectCount: (!isNaN(countVal) && countVal > 0) ? countVal : 1
      };
      actionMap.set(name, cfgObj);
      actionsList.push({ name: name, cfg: cfgObj });
    }
  });

  const poolSheet = ss.getSheetByName('Data_Pools');
  const poolLastRow = Math.max(poolSheet.getLastRow(), 2);
  const poolValues = poolSheet.getRange(2, 1, poolLastRow - 1, 3).getValues();
  const poolAWithState = new Array();
  const poolVehicles = new Array();

  poolValues.forEach(function(row) {
    const mapName = String(row.at(0) || '').trim();
    const mapStateStr = String(row.at(1) || '').trim();
    const vehName = String(row.at(2) || '').trim();
    if (mapName !== '') {
      poolAWithState.push({ name: mapName, isInitiallyAvailable: (mapStateStr !== '不可選') });
    }
    if (vehName !== '') poolVehicles.push(vehName);
  });

  // 優先尋找 Flow_Matrix(突圍賽) / Flow_Matrix(積分賽)，找不到則自動退回 Flow_Matrix
  const flowSheet = ss.getSheetByName('Flow_Matrix(' + modeKey + ')') || ss.getSheetByName('Flow_' + modeKey) || ss.getSheetByName('Flow_Matrix');

  const flowLastRow = flowSheet.getLastRow();
  const flowValues = flowSheet.getRange(2, 1, flowLastRow - 1, 5).getValues();
  const steps = new Array();
  let vehicleStepCount = 0;

  for (let i = 0; i < flowValues.length; i++) {
    const row = flowValues.at(i);
    const stepNum = row.at(0);
    if (stepNum !== '' && !isNaN(stepNum)) {
      const actions = new Array(
        String(row.at(1) || '').trim(),
        String(row.at(2) || '').trim(),
        String(row.at(3) || '').trim(),
        String(row.at(4) || '').trim()
      );

      let hasVehicle = false;
      actions.forEach(function(actName) {
        const cfg = actionMap.get(actName);
        if (cfg && cfg.uiStyle === 'VEHICLE') hasVehicle = true;
      });

      // 若已超過該場次設定的局數上限，自動截斷後續選圖與選車步驟
      if (vehicleStepCount >= limitGames) break;

      steps.push({ stepNumber: Number(stepNum), actions: actions });
      if (hasVehicle) vehicleStepCount++;
    }
  }

  cache.put(cacheKey, JSON.stringify({
    actionsList: actionsList,
    poolAWithState: poolAWithState,
    poolVehicles: poolVehicles,
    steps: steps
  }), 30);

  return { actionMap: actionMap, poolAWithState: poolAWithState, poolVehicles: poolVehicles, steps: steps };
}

function getPlayerFileId(ss, playerName) {
  const pSheet = ss.getSheetByName('Player_List');
  const lastRow = pSheet.getLastRow();
  if (lastRow < 2) return null;
  const data = pSheet.getRange(2, 1, lastRow - 1, 2).getValues();
  for (let i = 0; i < data.length; i++) {
    const row = data.at(i);
    if (String(row.at(0) || '').trim() === playerName) {
      return String(row.at(1) || '').trim();
    }
  }
  return null;
}

function debugPresetMap() {
  const res = getMatchState('選手1', 'R6');
  Logger.log('=== 偵錯結果 ===');
  Logger.log('狀態: ' + res.status);
  Logger.log('首圖陣列 (presetMaps): ' + JSON.stringify(res.presetMaps));
  Logger.log('分數物件 (scores): ' + JSON.stringify(res.scores));
}
