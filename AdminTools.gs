function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('🏆 賽事中控台')
    .addItem('1. 一鍵生成計分表與選手個人BP表', 'oneClickGenerateAllPrompt')
    .addItem('2. 立即更新規則快取', 'clearRuleCache')
    .addItem('3. 一鍵清空指定場次紀錄', 'resetMatchRecordsPrompt')
    .addItem('4. 單獨補建缺少的選手個人BP表', 'syncMissingPlayerSheetsPrompt')
    .addToUi();
}


function clearRuleCache() {
  CacheService.getScriptCache().remove('BP_RULE_ENGINE_CACHE');
  SpreadsheetApp.getUi().alert('✅ 規則快取已清除，網頁將於下一次刷新套用最新流程！');
}

function oneClickGenerateAllPrompt() {
  const htmlStr = [
    '<div style="font-family: \'Microsoft JhengHei\', sans-serif; padding: 10px 14px; color: #1e293b;">',
    '  <div style="margin-bottom: 14px;">',
    '    <div style="font-weight: bold; margin-bottom: 6px; font-size: 14px;">1. 請勾選賽制模式：</div>',
    '    <label style="margin-right: 18px; cursor: pointer; font-size: 14px;">',
    '      <input type="radio" name="gameMode" value="積分賽" checked onchange="onModeChange()"> 積分賽',
    '    </label>',
    '    <label style="cursor: pointer; font-size: 14px;">',
    '      <input type="radio" name="gameMode" value="突圍賽" onchange="onModeChange()"> 突圍賽',
    '    </label>',
    '  </div>',
    '  <div style="margin-bottom: 14px;">',
    '    <label style="font-weight: bold; display: block; margin-bottom: 6px; font-size: 14px;">2. 請選擇本次生成的「場數」：</label>',
    '    <select id="selMatches" style="width: 100%; padding: 7px; font-size: 14px; border-radius: 5px; border: 1px solid #cbd5e1;">',
    '      <option value="1">1 場</option><option value="2">2 場</option><option value="3">3 場</option>',
    '      <option value="4" selected>4 場</option><option value="5">5 場</option><option value="6">6 場</option>',
    '      <option value="7">7 場</option><option value="8">8 場</option><option value="10">10 場</option><option value="12">12 場</option>',
    '    </select>',
    '  </div>',
    '  <div style="margin-bottom: 18px;">',
    '    <label style="font-weight: bold; display: block; margin-bottom: 6px; font-size: 14px;">3. 請選擇每場比賽的「局數」：</label>',
    '    <select id="selGames" style="width: 100%; padding: 7px; font-size: 14px; border-radius: 5px; border: 1px solid #cbd5e1;">',
    '      <option value="5">5 局</option><option value="6">6 局</option><option value="7" selected>7 局</option>',
    '      <option value="8">8 局</option><option value="9">9 局</option><option value="12">12 局</option><option value="15">15 局</option>',
    '    </select>',
    '  </div>',
    '  <div style="text-align: right; display: flex; justify-content: flex-end; gap: 8px;">',
    '    <button onclick="google.script.host.close()" style="padding: 8px 14px; border: 1px solid #cbd5e1; background: #fff; border-radius: 5px; cursor: pointer;">取消</button>',
    '    <button id="btnRun" onclick="submitGen()" style="padding: 8px 18px; border: none; background: #0284c7; color: #fff; font-weight: bold; border-radius: 5px; cursor: pointer;">開始一鍵生成</button>',
    '  </div>',
    '</div>',
    '<script>',
    '  function onModeChange() {',
    '    var mode = document.querySelector(\'input[name="gameMode"]:checked\').value;',
    '    document.getElementById("selGames").value = (mode === "突圍賽") ? "15" : "7";',
    '  }',
    '  function submitGen() {',
    '    var btn = document.getElementById("btnRun");',
    '    btn.disabled = true; btn.textContent = "建置中，請稍候...";',
    '    var mode = document.querySelector(\'input[name="gameMode"]:checked\').value;',
    '    var matches = document.getElementById("selMatches").value;',
    '    var games = document.getElementById("selGames").value;',
    '    google.script.run.withSuccessHandler(function() { google.script.host.close(); }).runGenerationFromDialog(mode, matches, games);',
    '  }',
    '</script>'
  ].join('\n');

  const ui = SpreadsheetApp.getUi();
  const dialog = HtmlService.createHtmlOutput(htmlStr).setWidth(360).setHeight(290);
  ui.showModalDialog(dialog, '🚀 一鍵生成計分表與選手個人BP表');
}

function runGenerationFromDialog(gameMode, matchCount, gameCount) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  executeParallelGeneration(ss, gameMode, Number(matchCount), Number(gameCount));
}

function executeParallelGeneration(ss, gameMode, matchCount, gameCount) {
  const ui = SpreadsheetApp.getUi();
  const schedSheet = ss.getSheetByName('Schedule_Map');
  const schedData = schedSheet.getDataRange().getValues();
  const targetRows = new Array();
  const uniquePlayersSet = new Set();

  for (let i = 1; i < schedData.length; i++) {
    const row = schedData.at(i);
    const mId = String(row.at(1) || '').trim();
    const pA = String(row.at(2) || '').trim();
    const pB = String(row.at(3) || '').trim();
    const pC = String(row.at(4) || '').trim();
    const pD = String(row.at(5) || '').trim();
    const existingTargetLink = String(row.at(9) || '').trim();

    if ((mId !== '' || pA !== '' || pB !== '') && existingTargetLink === '') {
      targetRows.push({
        sheetRowNum: i + 1,
        matchId: mId || ('m' + (targetRows.length + 1)),
        players: new Array(pA, pB, pC, pD)
      });
      if (pA !== '') uniquePlayersSet.add(pA);
      if (pB !== '') uniquePlayersSet.add(pB);
      if (pC !== '') uniquePlayersSet.add(pC);
      if (pD !== '') uniquePlayersSet.add(pD);
      if (targetRows.length >= matchCount) break;
    }
  }

  while (targetRows.length < matchCount) {
    const newRowNum = schedSheet.getLastRow() + 1;
    const autoMatchId = ((gameMode === '積分賽') ? 'P' : 'B') + newRowNum;
    schedSheet.getRange(newRowNum, 1, 1, 7).setValues(new Array(new Array('R_NEW', autoMatchId, '', '', '', '', 1)));
    targetRows.push({
      sheetRowNum: newRowNum,
      matchId: autoMatchId,
      players: new Array('', '', '', '')
    });
  }

  const timeTag = Utilities.formatDate(new Date(), 'Asia/Taipei', 'MMdd_HHmm');
  const newFileName = gameMode + '_記分板_' + timeTag;
  const newFileUrl = buildStandaloneScoreboardFile(ss, newFileName, gameMode, targetRows, gameCount);

  targetRows.forEach(function(item) {
    schedSheet.getRange(item.sheetRowNum, 8, 1, 3).setValues(new Array(new Array(gameMode, gameCount, newFileUrl)));
  });

  CacheService.getScriptCache().remove('BP_RULE_ENGINE_CACHE');
  const newPlayersCreated = batchCreateMissingPlayerSheets(ss, Array.from(uniquePlayersSet));

  ui.alert(
    '🎉 獨立記分板與選手表建置完成！\n\n' +
    '1. 獨立記分板檔案：【' + newFileName + '】\n' +
    '   （網址已自動填入 Schedule_Map 的 J 欄，點擊即可開啟）\n' +
    '2. 選手個人 BP 表：本次新建 ' + newPlayersCreated + ' 份（已存在者自動保留）。'
  );
}

function colIndexToLetter(colIdx) {
  let temp = '';
  let letter = '';
  while (colIdx > 0) {
    temp = (colIdx - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    colIdx = (colIdx - temp - 1) / 26;
  }
  return letter;
}

function detectPublicBanColsCount(masterSs, gameMode) {
  const modeKey = String(gameMode || '突圍賽').trim();
  const actSheet = masterSs.getSheetByName('Action_Config');
  const actValues = actSheet.getRange(2, 1, actSheet.getLastRow() - 1, 6).getValues();
  const publicBanActions = new Set();

  actValues.forEach(function(row) {
    const actName = String(row.at(0) || '').trim();
    const revealMode = String(row.at(3) || 'IMMEDIATE').trim().toUpperCase();
    const uiStyle = String(row.at(4) || 'DEFAULT').trim().toUpperCase();
    if (actName !== '' && uiStyle === 'BAN' && revealMode === 'IMMEDIATE') {
      publicBanActions.add(actName);
    }
  });

  const flowSheet = masterSs.getSheetByName('Flow_Matrix(' + modeKey + ')') || masterSs.getSheetByName('Flow_' + modeKey) || masterSs.getSheetByName('Flow_Matrix');
  if (!flowSheet) return 0;

  const flowValues = flowSheet.getRange(2, 1, flowSheet.getLastRow() - 1, 5).getValues();
  const seatBanCounts = new Array(0, 0, 0, 0);

  flowValues.forEach(function(row) {
    const stepNum = row.at(0);
    if (stepNum !== '' && !isNaN(stepNum)) {
      for (let c = 0; c < 4; c++) {
        const actName = String(row.at(c + 1) || '').trim();
        if (publicBanActions.has(actName)) {
          seatBanCounts.splice(c, 1, seatBanCounts.at(c) + 1);
        }
      }
    }
  });

  return Math.max.apply(null, seatBanCounts);
}

function buildStandaloneScoreboardFile(masterSs, fileName, gameMode, targetRows, gameCount) {
  const newSs = SpreadsheetApp.create(fileName);
  const newFile = DriveApp.getFileById(newSs.getId());

  const folderId = String(masterSs.getSheetByName('Action_Config').getRange('H4').getValue() || '').trim();
  if (folderId) {
    try {
      newFile.moveTo(DriveApp.getFolderById(folderId));
    } catch (e) {
      Logger.log('移動記分板至資料夾略過: ' + e.message);
    }
  }

  const scoreSheet = newSs.getSheets().at(0);
  scoreSheet.setName('計分表');

  // 直接從中控台本身複製乾淨的「參照區」進新記分板（無外部檔案依賴，適合開源）
  const masterRefSheet = masterSs.getSheetByName('參照區');
  if (masterRefSheet) {
    const copiedRef = masterRefSheet.copyTo(newSs);
    copiedRef.setName('參照區');
  }

  const banColsCount = detectPublicBanColsCount(masterSs, gameMode);
  const firstGameCol = 4 + banColsCount;
  const totalCols = 3 + banColsCount + gameCount * 3;

  if (scoreSheet.getMaxColumns() < totalCols) {
    scoreSheet.insertColumnsAfter(scoreSheet.getMaxColumns(), totalCols - scoreSheet.getMaxColumns());
  }

  let currentRow = 2;
  targetRows.forEach(function(matchObj) {
    const hdrRow = currentRow;
    scoreSheet.getRange(hdrRow, 2).setValue(matchObj.matchId).setBackground('#1e293b').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
    scoreSheet.getRange(hdrRow, 3).setValue('分數').setBackground('#334155').setFontColor('#fde047').setFontWeight('bold').setHorizontalAlignment('center');

    // 繪製動態公開禁圖標題欄 (若有公開禁圖步驟)
    for (let b = 1; b <= banColsCount; b++) {
      const bCol = 3 + b;
      const bTitle = (banColsCount === 1) ? '公開禁圖' : ('公開禁圖' + b);
      scoreSheet.getRange(hdrRow, bCol).setValue(bTitle).setBackground('#450a0a').setFontColor('#fca5a5').setFontWeight('bold').setHorizontalAlignment('center');
    }

    // 繪製對戰局數標題欄 (自動順移 banColsCount 欄)
    for (let g = 1; g <= gameCount; g++) {
      const startCol = firstGameCol + (g - 1) * 3;
      scoreSheet.getRange(hdrRow, startCol).setValue('').setBackground('#0f172a').setFontColor('#38bdf8').setFontWeight('bold').setHorizontalAlignment('center');
      scoreSheet.getRange(hdrRow, startCol + 1).setValue('用車').setBackground('#1e293b').setFontColor('#a3e635').setFontWeight('bold').setHorizontalAlignment('center');
      scoreSheet.getRange(hdrRow, startCol + 2).setValue('讓秒').setBackground('#1e293b').setFontColor('#94a3b8').setFontWeight('bold').setHorizontalAlignment('center');
    }

    for (let p = 0; p < 4; p++) {
      const r = hdrRow + 1 + p;
      const scoreFormula = (gameMode === '積分賽')
        ? buildPointsModeFormula(hdrRow, r, gameCount, firstGameCol)
        : buildBreakoutModeFormula(hdrRow, r, gameCount, firstGameCol);

      scoreSheet.getRange(r, 2).setValue(matchObj.players.at(p) || '').setFontWeight('bold').setHorizontalAlignment('center');
      scoreSheet.getRange(r, 3).setFormula(scoreFormula).setFontWeight('bold').setHorizontalAlignment('center');

      for (let b = 1; b <= banColsCount; b++) {
        scoreSheet.getRange(r, 3 + b).setNumberFormat('@').setFontColor('#dc2626').setHorizontalAlignment('center');
      }

      for (let g = 1; g <= gameCount; g++) {
        const mapCol = firstGameCol + (g - 1) * 3;
        const handicapCol = mapCol + 2;
        scoreSheet.getRange(r, mapCol).setNumberFormat('@').setHorizontalAlignment('center');
        scoreSheet.getRange(r, handicapCol).setFormula(buildHandicapFormula(hdrRow, r, mapCol)).setHorizontalAlignment('center');
      }
    }

    scoreSheet.getRange(hdrRow, 2, 5, totalCols - 1).setBorder(true, true, true, true, true, true, '#94a3b8', SpreadsheetApp.BorderStyle.SOLID);
    currentRow += 7;
  });

  return newSs.getUrl();
}
function buildHandicapFormula(hdrRow, targetRow, mapCol) {
  const startP = hdrRow + 1;
  const endP = hdrRow + 4;
  const playersRange = '$B$' + startP + ':$B$' + endP;
  const mapColLetter = colIndexToLetter(mapCol);
  const mapCell = mapColLetter + '$' + hdrRow;
  const myCell = '$B' + targetRow;

  return '=IF(OR(TRIM(TO_TEXT(' + myCell + '))="", TRIM(TO_TEXT(' + mapCell + '))=""), "", IFERROR(LET(' +
    'players, ' + playersRange + ', ' +
    'mapName, TRIM(TO_TEXT(' + mapCell + ')), ' +
    'myName, TRIM(TO_TEXT(' + myCell + ')), ' +
    'refPlayers, \'參照區\'!$A$2:$I$60, ' +
    'refMaps, \'參照區\'!$J$2:$K$150, ' +
    'mapTier, VLOOKUP(mapName, refMaps, 2, FALSE), ' +
    'tierCol, MATCH(mapTier, \'參照區\'!$A$1:$I$1, 0), ' +
    'allGrads, BYROW(players, LAMBDA(p, LET(cp, TRIM(TO_TEXT(p)), IF(cp="", "", VLOOKUP(cp, refPlayers, 2, FALSE))))), ' +
    'maxGrad, MAX(allGrads), ' +
    'allRawSecs, BYROW(players, LAMBDA(p, LET(cp, TRIM(TO_TEXT(p)), IF(cp="", "", (maxGrad - VLOOKUP(cp, refPlayers, 2, FALSE)) * mapTier + INDEX(refPlayers, MATCH(cp, INDEX(refPlayers, 0, 1), 0), tierCol))))), ' +
    'myRawSec, (maxGrad - VLOOKUP(myName, refPlayers, 2, FALSE)) * mapTier + INDEX(refPlayers, MATCH(myName, INDEX(refPlayers, 0, 1), 0), tierCol), ' +
    'myRawSec - MIN(allRawSecs)), "查無選手或地圖"))';
}

function buildPointsModeFormula(hdrRow, targetRow, gameCount, firstGameCol) {
  const startP = hdrRow + 1;
  const endP = hdrRow + 4;
  const rowIdx = targetRow - hdrRow;
  const playersRange = '$B$' + startP + ':$B$' + endP;
  const gameTerms = new Array();

  for (let g = 1; g <= gameCount; g++) {
    const tColLetter = colIndexToLetter(firstGameCol + (g - 1) * 3);
    const tRange = '$' + tColLetter + '$' + startP + ':$' + tColLetter + '$' + endP;
    const term = 'LET(tRange, ' + tRange + ', ' +
      'pureTimes, BYROW(SEQUENCE(4), LAMBDA(i, LET(tStr, TRIM(TO_TEXT(INDEX(tRange, i))), ' +
      'IF(OR(INDEX(pNames, i)="", tStr="", ISERROR(FIND(":", tStr))), 999999, ' +
      'LET(parts, SPLIT(tStr, ":"), mins, VALUE(INDEX(parts, 1)), secs, VALUE(INDEX(parts, 2)), ' +
      'msStr, TRIM(INDEX(parts, 3)), msDiv, IF(LEN(msStr)>=3, 1000, 100), ' +
      'mins * 60 + secs + VALUE(msStr)/msDiv))))), ' +
      'minTime, MIN(pureTimes), myTime, INDEX(pureTimes, ' + rowIdx + '), ' +
      'IF(OR(minTime >= 999999, myTime >= 999999), 0, IF(myTime = minTime, 11, MAX(0, 10 - FLOOR(myTime - minTime)))))';
    gameTerms.push(term);
  }

  return '=LET(pNames, ' + playersRange + ', ' + gameTerms.join(' + ') + ')';
}

function buildBreakoutModeFormula(hdrRow, targetRow, gameCount, firstGameCol) {
  const startP = hdrRow + 1;
  const endP = hdrRow + 4;
  const rowIdx = targetRow - hdrRow;
  const playersRange = '$B$' + startP + ':$B$' + endP;
  const tCols = new Array();
  const vCols = new Array();
  const hCols = new Array();

  for (let g = 1; g <= gameCount; g++) {
    tCols.push(firstGameCol + (g - 1) * 3);
    vCols.push(firstGameCol + 1 + (g - 1) * 3);
    hCols.push(firstGameCol + 2 + (g - 1) * 3);
  }

  return '=LET(pNames, ' + playersRange + ', ' +
    'tCols, {' + tCols.join(',') + '}, ' +
    'vCols, {' + vCols.join(',') + '}, ' +
    'hCols, {' + hCols.join(',') + '}, ' +
    'finalScores, REDUCE({0,0,0,0}, SEQUENCE(' + gameCount + '), LAMBDA(acc, g, LET(' +
    'tc, INDEX(tCols, g), vc, INDEX(vCols, g), hc, INDEX(hCols, g), ' +
    'tRng, OFFSET($A$' + startP + ', 0, tc - 1, 4, 1), ' +
    'vRng, OFFSET($A$' + startP + ', 0, vc - 1, 4, 1), ' +
    'hRng, OFFSET($A$' + startP + ', 0, hc - 1, 4, 1), ' +
    'eff, BYROW(SEQUENCE(4), LAMBDA(i, LET(' +
    'tStr, TRIM(TO_TEXT(INDEX(tRng, i))), hVal, VALUE(INDEX(hRng, i)), ' +
    'IF(OR(INDEX(pNames, i)="", tStr="", ISERROR(FIND(":", tStr))), 999999, LET(' +
    'pts, SPLIT(tStr, ":"), m, VALUE(INDEX(pts, 1)), s, VALUE(INDEX(pts, 2)), ' +
    'ms, TRIM(INDEX(pts, 3)), div, IF(LEN(ms)>=3, 1000, 100), ' +
    'm * 60 + s + VALUE(ms)/div + IF(ISNUMBER(hVal), hVal, 0)))))), ' +
    'minT, MIN(eff), ' +
    'IF(minT >= 999999, acc, LET(' +
    'maxT, MAX(FILTER(eff, eff < 999999)), ' +
    'minS, MIN(FILTER(acc, TRANSPOSE(pNames)<>"")), ' +
    'maxS, MAX(FILTER(acc, TRANSPOSE(pNames)<>"")), ' +
    'BYROW(SEQUENCE(4), LAMBDA(i, LET(' +
    'curS, INDEX(acc, 1, i), myT, INDEX(eff, i), car, TRIM(TO_TEXT(INDEX(vRng, i))), ' +
    'isWin, IF(myT = minT, 1, 0), ' +
    'isLastS, AND(maxS > minS, curS = minS), ' +
    'isMatchPt, AND(NOT(isLastS), curS >= 3, curS < 4), ' +
    'penA, IF(AND(car="鑽A", isMatchPt, myT > minT), -0.5, 0), ' +
    'bonB, IF(AND(car="B車", myT < maxT), 0.5, 0), ' +
    'curS + isWin + penA + bonB)))))))), ' +
    'INDEX(finalScores, 1, ' + rowIdx + '))';
}

function buildPointsModeFormula(hdrRow, targetRow, gameCount) {
  const startP = hdrRow + 1;
  const endP = hdrRow + 4;
  const rowIdx = targetRow - hdrRow;
  const playersRange = '$B$' + startP + ':$B$' + endP;
  const gameTerms = new Array();

  for (let g = 1; g <= gameCount; g++) {
    const tColLetter = colIndexToLetter(4 + (g - 1) * 3);
    const tRange = '$' + tColLetter + '$' + startP + ':$' + tColLetter + '$' + endP;
    const term = 'LET(tRange, ' + tRange + ', ' +
      'pureTimes, BYROW(SEQUENCE(4), LAMBDA(i, LET(tStr, TRIM(TO_TEXT(INDEX(tRange, i))), ' +
      'IF(OR(INDEX(pNames, i)="", tStr="", ISERROR(FIND(":", tStr))), 999999, ' +
      'LET(parts, SPLIT(tStr, ":"), mins, VALUE(INDEX(parts, 1)), secs, VALUE(INDEX(parts, 2)), ' +
      'msStr, TRIM(INDEX(parts, 3)), msDiv, IF(LEN(msStr)>=3, 1000, 100), ' +
      'mins * 60 + secs + VALUE(msStr)/msDiv))))), ' +
      'minTime, MIN(pureTimes), myTime, INDEX(pureTimes, ' + rowIdx + '), ' +
      'IF(OR(minTime >= 999999, myTime >= 999999), 0, IF(myTime = minTime, 11, MAX(0, 10 - FLOOR(myTime - minTime)))))';
    gameTerms.push(term);
  }

  return '=LET(pNames, ' + playersRange + ', ' + gameTerms.join(' + ') + ')';
}

function buildBreakoutModeFormula(hdrRow, targetRow, gameCount) {
  const startP = hdrRow + 1;
  const endP = hdrRow + 4;
  const rowIdx = targetRow - hdrRow;
  const playersRange = '$B$' + startP + ':$B$' + endP;
  const tCols = new Array();
  const vCols = new Array();
  const hCols = new Array();

  for (let g = 1; g <= gameCount; g++) {
    tCols.push(4 + (g - 1) * 3);
    vCols.push(5 + (g - 1) * 3);
    hCols.push(6 + (g - 1) * 3);
  }

  return '=LET(pNames, ' + playersRange + ', ' +
    'tCols, {' + tCols.join(',') + '}, ' +
    'vCols, {' + vCols.join(',') + '}, ' +
    'hCols, {' + hCols.join(',') + '}, ' +
    'finalScores, REDUCE({0,0,0,0}, SEQUENCE(' + gameCount + '), LAMBDA(acc, g, LET(' +
    'tc, INDEX(tCols, g), vc, INDEX(vCols, g), hc, INDEX(hCols, g), ' +
    'tRng, OFFSET($A$' + startP + ', 0, tc - 1, 4, 1), ' +
    'vRng, OFFSET($A$' + startP + ', 0, vc - 1, 4, 1), ' +
    'hRng, OFFSET($A$' + startP + ', 0, hc - 1, 4, 1), ' +
    'eff, BYROW(SEQUENCE(4), LAMBDA(i, LET(' +
    'tStr, TRIM(TO_TEXT(INDEX(tRng, i))), hVal, VALUE(INDEX(hRng, i)), ' +
    'IF(OR(INDEX(pNames, i)="", tStr="", ISERROR(FIND(":", tStr))), 999999, LET(' +
    'pts, SPLIT(tStr, ":"), m, VALUE(INDEX(pts, 1)), s, VALUE(INDEX(pts, 2)), ' +
    'ms, TRIM(INDEX(pts, 3)), div, IF(LEN(ms)>=3, 1000, 100), ' +
    'm * 60 + s + VALUE(ms)/div + IF(ISNUMBER(hVal), hVal, 0)))))), ' +
    'minT, MIN(eff), ' +
    'IF(minT >= 999999, acc, LET(' +
    'maxT, MAX(FILTER(eff, eff < 999999)), ' +
    'minS, MIN(FILTER(acc, TRANSPOSE(pNames)<>"")), ' +
    'maxS, MAX(FILTER(acc, TRANSPOSE(pNames)<>"")), ' +
    'BYROW(SEQUENCE(4), LAMBDA(i, LET(' +
    'curS, INDEX(acc, 1, i), myT, INDEX(eff, i), car, TRIM(TO_TEXT(INDEX(vRng, i))), ' +
    'isWin, IF(myT = minT, 1, 0), ' +
    'isLastS, AND(maxS > minS, curS = minS), ' +
    'isMatchPt, AND(NOT(isLastS), curS >= 3, curS < 4), ' +
    'penA, IF(AND(car="鑽A", isMatchPt, myT > minT), -0.5, 0), ' +
    'bonB, IF(AND(car="B車", myT < maxT), 0.5, 0), ' +
    'curS + isWin + penA + bonB)))))))), ' +
    'INDEX(finalScores, 1, ' + rowIdx + '))';
}

function batchCreateMissingPlayerSheets(ss, playerNamesList) {
  const actSheet = ss.getSheetByName('Action_Config');
  const templateId = String(actSheet.getRange('H1').getValue() || '').trim();
  const folderId = String(actSheet.getRange('H4').getValue() || '').trim();
  if (!templateId) return 0;

  const pListSheet = ss.getSheetByName('Player_List');
  const existingData = pListSheet.getDataRange().getValues();
  const existingMap = new Map();
  for (let i = 1; i < existingData.length; i++) {
    const name = String(existingData.at(i).at(0) || '').trim();
    const id = String(existingData.at(i).at(1) || '').trim();
    if (name !== '' && id !== '') existingMap.set(name, id);
  }

  let createdCount = 0;
  const templateFile = DriveApp.getFileById(templateId);
  const targetFolder = folderId ? DriveApp.getFolderById(folderId) : null;

  playerNamesList.forEach(function(pName) {
    if (pName !== '' && !existingMap.has(pName)) {
      const copyFile = targetFolder
        ? templateFile.makeCopy(pName + '_BP個人表', targetFolder)
        : templateFile.makeCopy(pName + '_BP個人表');
      copyFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
      pListSheet.appendRow(new Array(pName, copyFile.getId()));
      createdCount++;
    }
  });
  return createdCount;
}

function resetMatchRecordsPrompt() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('🔄 一鍵重置場次紀錄', '請輸入要清空重置的「場次代號」（例如：m34）：', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const targetMatchId = res.getResponseText().trim();
  if (!targetMatchId) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const schedData = ss.getSheetByName('Schedule_Map').getDataRange().getValues();
  let foundPlayers = null;
  let foundRound = '';

  for (let i = 1; i < schedData.length; i++) {
    const row = schedData.at(i);
    if (String(row.at(1) || '').trim().toLowerCase() === targetMatchId.toLowerCase()) {
      foundRound = String(row.at(0) || '').trim();
      foundPlayers = new Array(
        String(row.at(2) || '').trim(),
        String(row.at(3) || '').trim(),
        String(row.at(4) || '').trim(),
        String(row.at(5) || '').trim()
      );
      break;
    }
  }
  if (!foundPlayers) { ui.alert('❌ 找不到場次代號 [' + targetMatchId + ']！'); return; }

  // 清除該場次的高速記憶體快取
  CacheService.getScriptCache().remove('FAST_BP_' + foundRound + '_' + targetMatchId);

  let clearedCount = 0;
  foundPlayers.forEach(function(pName) {
    if (pName !== '') {
      const fId = getPlayerFileId(ss, pName);
      if (fId) {
        const pSheet = SpreadsheetApp.openById(fId).getSheetByName('BP_Record');
        pSheet.getRange('B2:E60').clearContent();
        pSheet.getRange('H1:H3').clearContent();
        clearedCount++;
      }
    }
  });
  ui.alert('✅ 已清空場次 [' + targetMatchId + '] 的記憶體快取與共 ' + clearedCount + ' 位選手的個人BP表紀錄！');
}

/**
 * 掃描 Schedule_Map 所有已填寫的選手名稱，一鍵補建尚無個人表的選手檔案
 */
function syncMissingPlayerSheetsPrompt() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const schedSheet = ss.getSheetByName('Schedule_Map');
  if (!schedSheet) return;

  const schedData = schedSheet.getDataRange().getValues();
  const uniquePlayersSet = new Set();

  for (let i = 1; i < schedData.length; i++) {
    const row = schedData.at(i);
    for (let c = 2; c <= 5; c++) {
      const pName = String(row.at(c) || '').trim();
      if (pName !== '') uniquePlayersSet.add(pName);
    }
  }

  if (uniquePlayersSet.size === 0) {
    ui.alert('⚠️ 目前 Schedule_Map 中尚未填寫任何選手名稱！');
    return;
  }

  const createdCount = batchCreateMissingPlayerSheets(ss, Array.from(uniquePlayersSet));
  ui.alert('✅ 補建掃描完成！\n本次共為 ' + createdCount + ' 位新選手建立了個人 BP 表（已存在者自動保留）。');
}
