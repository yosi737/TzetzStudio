// ==========================================================================
// 7. תקשורת API מול ממשק חדר ההקלטות (משיכת נתונים ועדכון סטטוסים)
// ==========================================================================


function getRecordingsData() {
 try {
   var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
   var sheet = ss.getSheetByName("מעקב הקלטות");
   if (!sheet) return [];
  
   var data = sheet.getDataRange().getValues();
   var projectsMap = {};
  
   // מתחילים משורה 2 (מדלגים על הכותרות)
   for (var i = 1; i < data.length; i++) {
     var category = data[i][0], project = data[i][1], chapters = data[i][2];
     var code = data[i][3], charName = data[i][4], actor = data[i][5];
     var paragraphs = data[i][6], status = data[i][7];
    
     if (!project) continue;
    
     if (!projectsMap[project]) {
       projectsMap[project] = {
         name: project, category: category, characters: [],
         totalChars: 0, recordedChars: 0
       };
     }
    
     var isDone = (status === "הוקלט" || status === "V");
     projectsMap[project].characters.push({
       row: i + 1, chapters: chapters, code: code, charName: charName,
       actor: actor, paragraphs: paragraphs, isRecorded: isDone
     });
    
     projectsMap[project].totalChars++;
     if (isDone) projectsMap[project].recordedChars++;
   }
  
   var result = [];
   for (var key in projectsMap) {
     var p = projectsMap[key];
     p.progress = p.totalChars > 0 ? Math.round((p.recordedChars / p.totalChars) * 100) : 0;
     result.push(p);
   }
   return result;
 } catch (e) { return []; }
}


function toggleRecordingStatus(row, isRecorded) {
 try {
   var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
   ss.getSheetByName("מעקב הקלטות").getRange(row, 8).setValue(isRecorded ? "הוקלט" : "ממתין");
   return { success: true };
 } catch(e) { return { success: false, message: e.message }; }
}


function assignActorFromRecordings(row, category, project, charName, charCode, newActor) {
 try {
   var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
   // 1. מעדכנים בטבלת ההקלטות שיוצג לטכנאי
   ss.getSheetByName("מעקב הקלטות").getRange(row, 6).setValue(newActor);
   // 2. שומרים במאגר השחקנים הרשמי לתמיד
   var dbSheet = ss.getSheetByName(CONFIG.SHEET_NAME_ACTORS);
   dbSheet.appendRow([category, project, charName, newActor, "קבוע", charCode]);
   return { success: true, message: "השחקן שובץ ונשמר במאגר בהצלחה!" };
 } catch(e) { return { success: false, message: e.message }; }
}

