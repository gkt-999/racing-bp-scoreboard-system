function getMatchScheduleConfig(ss, roundName, matchId) {
  const actSheet = ss.getSheetByName('Action_Config');
  const fallbackFileId = String(actSheet.getRange('H2').getValue() || '').trim();
  const fallbackSheetName = String(actSheet.getRange('H3').getValue() || '').trim().replace('{ROUND}', roundName);
  const config = {
    presetCount: 1,
    gameMode: '突圍賽',
    maxGames: 15,
    targetFileId: fallbackFileId,
    targetSheetName: fallbackSheetName,
    isStandaloneFile: false
  };

  const schedSheet = ss.getSheetByName('Schedule_Map');
  if (!schedSheet) return config;

  const data = schedSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const row = data.at(i);
    if (String(row.at(0) || '').trim() === roundName && String(row.at(1) || '').trim().toLowerCase() === matchId.toLowerCase()) {
      const rawPreset = row.at(6);
      if (rawPreset !== '' && rawPreset !== null && rawPreset !== undefined && !isNaN(Number(rawPreset))) {
        config.presetCount = Number(rawPreset);
      }
      const modeVal = String(row.at(7) || '').trim();
      if (modeVal !== '') config.gameMode = modeVal;

      const gamesVal = Number(row.at(8));
      if (!isNaN(gamesVal) && gamesVal > 0) config.maxGames = gamesVal;

      const customLink = String(row.at(9) || '').trim();
      if (customLink !== '') {
        const idMatch = customLink.match(/\/d\/([a-zA-Z0-9-_]+)/);
        config.targetFileId = idMatch ? idMatch.at(1) : customLink;
        config.targetSheetName = '計分表';
        config.isStandaloneFile = true;
      }
      break;
    }
  }
  return config;
}

function openTargetScoreboardSheet(matchCfg) {
  if (!matchCfg.targetFileId) return null;
  const sbSs = SpreadsheetApp.openById(matchCfg.targetFileId);
  const sheetByName = sbSs.getSheetByName(matchCfg.targetSheetName);
  if (sheetByName) return sheetByName;
  if (matchCfg.isStandaloneFile) {
    return sbSs.getSheets().at(0);
  }
  return null;
}

/**
 * 動態掃描該場次標題列，計算「公開禁圖」佔了幾欄 (0, 1, 2...)
 */
function countScoreboardBanCols(sbSheet, anchorRow) {
  const maxCols = sbSheet.getLastColumn();
  if (maxCols < 4) return 0;
  const hdrVals = sbSheet.getRange(anchorRow, 4, 1, maxCols - 3).getDisplayValues().at(0);
  let banCount = 0;
  for (let i = 0; i < hdrVals.length; i++) {
    const title = String(hdrVals.at(i) || '').trim();
    if (title.indexOf('公開禁圖') === 0) {
      banCount++;
    } else {
      break;
    }
  }
  return banCount;
}

function getScoreboardMeta(ss, matchInfo, matchCfg) {
  const result = { presetMaps: new Array(), scores: { A: '', B: '', C: '', D: '' } };
  const sbSheet = openTargetScoreboardSheet(matchCfg);
  if (!sbSheet) return result;

  const colBValues = sbSheet.getRange(1, 2, sbSheet.getLastRow(), 1).getDisplayValues();
  let anchorRow = -1;
  for (let r = 0; r < colBValues.length; r++) {
    if (String(colBValues.at(r).at(0) || '').trim().toLowerCase() === matchInfo.matchId.toLowerCase()) {
      anchorRow = r + 1;
      break;
    }
  }
  if (anchorRow === -1) return result;

  const banOffset = countScoreboardBanCols(sbSheet, anchorRow);
  const firstGameCol = 4 + banOffset;
  const maxCols = sbSheet.getLastColumn();

  for (let i = 1; i <= matchCfg.presetCount; i++) {
    const targetCol = firstGameCol + (i - 1) * 3;
    if (targetCol <= maxCols) {
      const mapText = String(sbSheet.getRange(anchorRow, targetCol).getDisplayValue() || '').trim();
      result.presetMaps.push(mapText);
    }
  }

  const scoreVals = sbSheet.getRange(anchorRow + 1, 3, 4, 1).getDisplayValues();
  result.scores.A = String(scoreVals.at(0).at(0) || '').trim();
  result.scores.B = String(scoreVals.at(1).at(0) || '').trim();
  result.scores.C = String(scoreVals.at(2).at(0) || '').trim();
  result.scores.D = String(scoreVals.at(3).at(0) || '').trim();
  return result;
}
function syncMatchToScoreboard(ss, roundName, matchId) {
  const matchCfg = getMatchScheduleConfig(ss, roundName, matchId);
  const sbSheet = openTargetScoreboardSheet(matchCfg);
  if (!sbSheet) return;

  const schedSheet = ss.getSheetByName('Schedule_Map');
  const schedData = schedSheet.getDataRange().getValues();
  let targetPlayers = null;

  for (let i = 1; i < schedData.length; i++) {
    const row = schedData.at(i);
    if (String(row.at(0) || '').trim() === roundName && String(row.at(1) || '').trim() === matchId) {
      targetPlayers = new Array(
        String(row.at(2) || '').trim(),
        String(row.at(3) || '').trim(),
        String(row.at(4) || '').trim(),
        String(row.at(5) || '').trim()
      );
      break;
    }
  }
  if (!targetPlayers) return;

  const firstPlayer = targetPlayers.find(function(name) { return name !== ''; });
  if (!firstPlayer) return;
  const pFileId = getPlayerFileId(ss, firstPlayer);
  if (!pFileId) return;

  const rules = parseRuleEngine(ss, matchCfg.gameMode, matchCfg.maxGames);
  const pSheet = SpreadsheetApp.openById(pFileId).getSheetByName('BP_Record');
  const recordValues = pSheet.getRange(2, 2, rules.steps.length, 4).getValues();

  const colBValues = sbSheet.getRange(1, 2, sbSheet.getLastRow(), 1).getDisplayValues();
  let anchorRow = -1;
  for (let r = 0; r < colBValues.length; r++) {
    if (String(colBValues.at(r).at(0) || '').trim().toLowerCase() === matchId.toLowerCase()) {
      anchorRow = r + 1;
      break;
    }
  }
  if (anchorRow === -1) return;

  const banOffset = countScoreboardBanCols(sbSheet, anchorRow);
  const firstGameCol = 4 + banOffset;
  const seatBanOrders = new Array(0, 0, 0, 0);
  let pickOrder = matchCfg.presetCount;
  let vehicleOrder = 0;

  rules.steps.forEach(function(stepRule, rIdx) {
    const rowRecord = recordValues.at(rIdx);
    let hasPickAction = false;
    let hasVehicleAction = false;

    for (let c = 0; c < 4; c++) {
      const actName = stepRule.actions.at(c);
      const actCfg = rules.actionMap.get(actName);
      if (actCfg) {
        if (actCfg.uiStyle === 'BAN' && actCfg.revealMode === 'IMMEDIATE') {
          const newOrder = seatBanOrders.at(c) + 1;
          seatBanOrders.splice(c, 1, newOrder);
          const val = String(rowRecord.at(c) || '').trim();
          if (val !== '' && newOrder <= banOffset) {
            writeCellBypassValidation(sbSheet, anchorRow + 1 + c, 3 + newOrder, val);
          }
        }
        if (actCfg.uiStyle === 'PICK') hasPickAction = true;
        if (actCfg.uiStyle === 'VEHICLE') hasVehicleAction = true;
      }
    }

    if (hasPickAction) {
      pickOrder++;
      const targetCol = firstGameCol + (pickOrder - 1) * 3;
      for (let c = 0; c < 4; c++) {
        const val = String(rowRecord.at(c) || '').trim();
        if (val !== '') {
          writeCellBypassValidation(sbSheet, anchorRow, targetCol, val);
          break;
        }
      }
    }

    if (hasVehicleAction) {
      vehicleOrder++;
      const targetCol = (firstGameCol + 1) + (vehicleOrder - 1) * 3;
      for (let c = 0; c < 4; c++) {
        const val = String(rowRecord.at(c) || '').trim();
        if (val !== '') {
          writeCellBypassValidation(sbSheet, anchorRow + 1 + c, targetCol, val);
        }
      }
    }
  });
}

function writeCellBypassValidation(sheet, row, col, value) {
  const cell = sheet.getRange(row, col);
  if (String(cell.getDisplayValue() || '').trim() === String(value).trim()) return;
  const validation = cell.getDataValidation();
  if (validation) {
    cell.clearDataValidations();
    cell.setValue(value);
    cell.setDataValidation(validation);
  } else {
    cell.setValue(value);
  }
}

function restoreHistoryFromScoreboard(ss, pSheet, matchInfo, rules, matchCfg) {
  const sbSheet = openTargetScoreboardSheet(matchCfg);
  if (!sbSheet) return;

  const colBValues = sbSheet.getRange(1, 2, sbSheet.getLastRow(), 1).getDisplayValues();
  let anchorRow = -1;
  for (let r = 0; r < colBValues.length; r++) {
    if (String(colBValues.at(r).at(0) || '').trim().toLowerCase() === matchInfo.matchId.toLowerCase()) {
      anchorRow = r + 1;
      break;
    }
  }
  if (anchorRow === -1) return;

  const banOffset = countScoreboardBanCols(sbSheet, anchorRow);
  const firstGameCol = 4 + banOffset;
  const maxCols = sbSheet.getLastColumn();
  const blockValues = sbSheet.getRange(anchorRow, 1, 5, maxCols).getDisplayValues();
  const seatBanOrders = new Array(0, 0, 0, 0);
  let pickOrder = matchCfg.presetCount;
  let vehicleOrder = 0;
  let hasRestoredData = false;
  const matrixToRestore = new Array();

  rules.steps.forEach(function(stepRule) {
    const rowArr = new Array('', '', '', '');
    let hasPickAction = false;
    let pickSeatIdx = -1;
    let hasVehicleAction = false;

    for (let c = 0; c < 4; c++) {
      const actName = stepRule.actions.at(c);
      const actCfg = rules.actionMap.get(actName);
      if (actCfg) {
        if (actCfg.uiStyle === 'BAN' && actCfg.revealMode === 'IMMEDIATE') {
          const newOrder = seatBanOrders.at(c) + 1;
          seatBanOrders.splice(c, 1, newOrder);
          const banColIdx = (3 + newOrder) - 1;
          if (banColIdx < maxCols) {
            const banVal = String(blockValues.at(1 + c).at(banColIdx) || '').trim();
            if (banVal !== '') {
              rowArr.splice(c, 1, banVal);
              hasRestoredData = true;
            }
          }
        }
        if (actCfg.uiStyle === 'PICK') { hasPickAction = true; pickSeatIdx = c; }
        if (actCfg.uiStyle === 'VEHICLE') { hasVehicleAction = true; }
      }
    }

    if (hasPickAction) {
      pickOrder++;
      const targetColIdx = (firstGameCol + (pickOrder - 1) * 3) - 1;
      if (targetColIdx < maxCols) {
        const mapVal = String(blockValues.at(0).at(targetColIdx) || '').trim();
        if (mapVal !== '' && pickSeatIdx !== -1) {
          rowArr.splice(pickSeatIdx, 1, mapVal);
          hasRestoredData = true;
        }
      }
    }

    if (hasVehicleAction) {
      vehicleOrder++;
      const targetColIdx = ((firstGameCol + 1) + (vehicleOrder - 1) * 3) - 1;
      if (targetColIdx < maxCols) {
        for (let c = 0; c < 4; c++) {
          if (stepRule.actions.at(c) !== '') {
            const carVal = String(blockValues.at(1 + c).at(targetColIdx) || '').trim();
            if (carVal !== '') {
              rowArr.splice(c, 1, carVal);
              hasRestoredData = true;
            }
          }
        }
      }
    }
    matrixToRestore.push(rowArr);
  });

  if (hasRestoredData && matrixToRestore.length > 0) {
    pSheet.getRange(2, 2, matrixToRestore.length, 4).setValues(matrixToRestore);
  }
}
