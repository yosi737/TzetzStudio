function submitManualMissingFromWeb(rowIndex, projectName, categoryName, characterInput, newActorName, permStatus) {
 try {
   var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
   var charCode = "", characterName = characterInput;
   var codeSplitMatch = characterInput.match(/^(\d+)\s*[-–—]\s*(.+)$/);
   if (codeSplitMatch) { charCode = codeSplitMatch[1].trim(); characterName = codeSplitMatch[2].trim(); }
   var combinedRole = charCode ? (charCode + " - " + characterName) : characterName;
  
   var missingSheet = ss.getSheetByName(CONFIG.SHEET_NAME_MISSING);
   if (!missingSheet) { missingSheet = ss.insertSheet(CONFIG.SHEET_NAME_MISSING); missingSheet.appendRow(["תאריך", "קטגוריה", "פרויקט", "דמות/תפקיד", "שחקן מבצע", "טקסט חסר", "סטטוס"]); }
   if (isDuplicateMissing(projectName, combinedRole, missingSheet)) return { status: 'duplicate', message: 'החוסר הזה כבר קיים במערכת.' };
  
   var dbSheet = ss.getSheetByName(CONFIG.SHEET_NAME_ACTORS);
   if (!dbSheet) { dbSheet = ss.insertSheet(CONFIG.SHEET_NAME_ACTORS); dbSheet.appendRow(["קטגוריה", "פרויקט", "דמות", "שחקן מבצע", "קביעות", "קוד דמות"]); }
  
   var finalActor = "";
   if (newActorName) {
     finalActor = newActorName; dbSheet.appendRow([categoryName, projectName, characterName, finalActor, permStatus || "עונתי", charCode]);
   } else {
     finalActor = getActorFromDB(categoryName, characterName, charCode, dbSheet);
     if (!finalActor || finalActor === "טרם שובץ") return { status: 'need_actor', charDisplay: combinedRole, isTeamSeven: (categoryName === "צוות שבע") };
   }
  
   var fd = formatDate(new Date()) + " " + new Date().toLocaleTimeString('he-IL').substring(0,5);
   missingSheet.appendRow([fd, categoryName, projectName, combinedRole, finalActor, "תפקיד שלם (דיווח ממסך הניהול)", "חסר"]);
  
   var mainSheet = ss.getSheetByName(CONFIG.SHEET_NAME_MAIN);
   if (mainSheet.getRange(rowIndex, CONFIG.COLS.MISSING_MARK).getValue() !== true) mainSheet.getRange(rowIndex, CONFIG.COLS.MISSING_MARK).setValue(true);
  
   return { status: 'success', message: 'התפקיד התווסף לחוסרים והפרויקט סומן ב-V.' };
 } catch(e) { return { status: 'error', message: e.message }; }
}


function processManualMultiFromUI(selectedProjects, characterName) {
 const ss = SpreadsheetApp.getActiveSpreadsheet();
 let charCode = ""; const codeSplitMatch = characterName.match(/^(\d+)\s*[-–—]\s*(.+)$/);
 if (codeSplitMatch) { charCode = codeSplitMatch[1].trim(); characterName = codeSplitMatch[2].trim(); }
 let dbSheet = ss.getSheetByName(CONFIG.SHEET_NAME_ACTORS); if (!dbSheet) { dbSheet = ss.insertSheet(CONFIG.SHEET_NAME_ACTORS); dbSheet.appendRow(["קטגוריה", "פרויקט", "דמות", "שחקן מבצע", "קביעות", "קוד דמות"]); }
 let missingSheet = ss.getSheetByName(CONFIG.SHEET_NAME_MISSING); if (!missingSheet) { missingSheet = ss.insertSheet(CONFIG.SHEET_NAME_MISSING); missingSheet.appendRow(["תאריך", "קטגוריה", "פרויקט", "דמות/תפקיד", "שחקן מבצע", "טקסט חסר", "סטטוס"]); }
 let mainSheet = ss.getSheetByName(CONFIG.SHEET_NAME_MAIN), actorCache = {}, addedCount = 0, skippedCount = 0;


 for (let p of selectedProjects) {
   let combinedRole = charCode ? (charCode + " - " + characterName) : characterName;
   if (isDuplicateMissing(p.project, combinedRole, missingSheet)) { skippedCount++; continue; }
   let cacheKey = p.category + "_" + characterName, actorName = actorCache[cacheKey];
   if (!actorName) {
     actorName = getActorFromDB(p.category, characterName, charCode, dbSheet);
     if (!actorName || actorName === "טרם שובץ") { actorName = "טרם שובץ"; dbSheet.appendRow([p.category, p.project, characterName, actorName, "דורש שיבוץ ידני", charCode]); }
     actorCache[cacheKey] = actorName;
   }
   missingSheet.appendRow([Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm"), p.category, p.project, combinedRole, actorName, "תפקיד שלם (דיווח מרובה)", "חסר"]);
   if (p.row && mainSheet) if (mainSheet.getRange(p.row, CONFIG.COLS.MISSING_MARK).getValue() !== true) mainSheet.getRange(p.row, CONFIG.COLS.MISSING_MARK).setValue(true);
   addedCount++;
 }
 return { added: addedCount, skipped: skippedCount };
}


function markMissingItemCompleted(rowIndex) {
 try {
   var ss = SpreadsheetApp.openById(SPREADSHEET_ID), sheetMissing = ss.getSheetByName(CONFIG.SHEET_NAME_MISSING), sheetMain = ss.getSheetByName(CONFIG.SHEET_NAME_MAIN);
   sheetMissing.getRange(rowIndex, 7).setValue('הושלם');
   if (sheetMissing.getMaxColumns() < 8) { sheetMissing.insertColumnAfter(7); sheetMissing.getRange(1, 8).setValue('תאריך השלמה'); }
   sheetMissing.getRange(rowIndex, 8).setValue(new Date()); SpreadsheetApp.flush();
  
   var projectName = sheetMissing.getRange(rowIndex, 3).getValue(), data = sheetMissing.getDataRange().getValues(), allCompleted = true, hasAny = false, rowsToArchive = [];
   for (var i = 1; i < data.length; i++) {
     if (data[i][2] === projectName) {
       hasAny = true;
       if (data[i][6] !== 'הושלם') { allCompleted = false; break; } else { rowsToArchive.push({ rowNum: i + 1, rowData: data[i] }); }
     }
   }
   if (hasAny && allCompleted) {
     var archiveSheet = ss.getSheetByName('ארכיון חוסרים');
     if (!archiveSheet) { archiveSheet = ss.insertSheet('ארכיון חוסרים'); archiveSheet.appendRow(["תאריך", "קטגוריה", "פרויקט", "דמות/תפקיד", "שחקן מבצע", "טקסט חסר", "סטטוס", "תאריך השלמה"]); }
     rowsToArchive.reverse().forEach(function(item) { archiveSheet.appendRow(item.rowData); sheetMissing.deleteRow(item.rowNum); });
     var mainData = sheetMain.getDataRange().getValues();
     for (var j = 2; j < mainData.length; j++) if (mainData[j][CONFIG.COLS.PROJECT - 1] === projectName) { sheetMain.getRange(j + 1, CONFIG.COLS.MISSING_MARK).setValue(false); break; }
     return { success: true, message: 'מעולה! כל התפקידים בפרויקט זה הושלמו.\nהפרויקט נוקה מהמערכת והסימון הוסר.', forceRefresh: true };
   }
   return { success: true, message: 'חוסר עודכן בהצלחה. נותרו חוסרים נוספים בפרויקט.' };
 } catch (e) { return { success: false, message: e.message }; }
}


function isDuplicateMissing(projectName, combinedRole, missingSheet) {
 if (!missingSheet) return false; const data = missingSheet.getDataRange().getValues();
 for (let i = 1; i < data.length; i++) if (data[i][2] === projectName && data[i][3] === combinedRole && data[i][6] !== "הושלם") return true;
 return false;
}
