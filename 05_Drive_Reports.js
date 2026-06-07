// ==========================================================================
// 5. אינדקס דרייב, דוחות מרוכזים, מיילים יומיים, ותזכורות (Triggers)
// ==========================================================================

function syncDriveToSheetManual() { 
  const ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActiveSpreadsheet(), indexSheet = ss.getSheetByName(CONFIG.SHEET_NAME_INDEX) || ss.insertSheet(CONFIG.SHEET_NAME_INDEX); 
  indexSheet.clear(); indexSheet.appendRow(["שם הקובץ", "נתיב התיקייה", "מזהה קובץ (ID)"]); 
  try { 
    const data = []; 
    CONFIG.ROOT_FOLDER_IDS.forEach(function(folderId) { let folder = DriveApp.getFolderById(folderId); scanFolderDeep(folder, folder.getName(), data); });
    if (data.length > 0) indexSheet.getRange(2, 1, data.length, data[0].length).setValues(data); 
    ui.alert("✅ סנכרון הושלם", "אינדקס הקבצים עודכן בהצלחה מכל התיקיות.", ui.ButtonSet.OK); 
  } catch (e) { ui.alert("❌ שגיאה בסנכרון: " + e.message); } 
}
function scanFolderDeep(folder, path, data) { const docs = folder.getFilesByType(MimeType.GOOGLE_DOCS); while (docs.hasNext()) { let f = docs.next(); if (!f.isTrashed()) data.push([f.getName(), path, f.getId()]); } const wordDocs = folder.getFilesByType(MimeType.MICROSOFT_WORD); while (wordDocs.hasNext()) { let f = wordDocs.next(); if (!f.isTrashed()) data.push([f.getName(), path, f.getId()]); } const subFolders = folder.getFolders(); while (subFolders.hasNext()) { let sub = subFolders.next(); if (!sub.isTrashed()) scanFolderDeep(sub, path + " > " + sub.getName(), data); } }
function searchInIndex(targetName) { const indexSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME_INDEX); if (!indexSheet) return []; const data = indexSheet.getDataRange().getValues(), cleanTarget = targetName.toString().toLowerCase().replace(/['".]/g, "").trim(), results = []; for (let i = 1; i < data.length; i++) { const cleanFile = data[i][0].toString().toLowerCase().replace(/['".]/g, "").trim(); if (cleanFile.includes(cleanTarget) || cleanTarget.includes(cleanFile)) results.push({ id: data[i][2], name: data[i][0] }); } return results.slice(0, 10);  }

// --- דוחות נשלחים לפי דרישה מתוך האקסל ---
function sendFullMissingReport() { const ui = SpreadsheetApp.getUi(), ms = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME_MISSING); if (!ms) return; const data = ms.getDataRange().getValues(); let openItems = data.slice(1).filter(r => r[6] === "חסר" || r[6] === ""); if (openItems.length === 0) return ui.alert("✅ נקי", "אין חוסרים פתוחים במערכת.", ui.ButtonSet.OK); const emails = [{ name: "י. שפיגלר", email: "yosiglr2@gmail.com" }, { name: "ל. שפיגלר", email: "7116785@gmail.com" }, { name: "י. יוטקובסקי", email: "yotav7@gmail.com" }, { name: "ח. רוז", email: "ch6150805@gmail.com" }, { name: "ש. מנדל", email: "ca6150805@gmail.com" }, { name: "ח. קנפלמכר", email: "avt6150805@gmail.com" }]; let pt = "למי תרצה לשלוח את הדו״ח המלא?\n\n💡 בחר מספר מהרשימה:\n"; emails.forEach((e, i) => pt += (i + 1) + ". " + e.name + "\n"); const res = ui.prompt("שליחת דוח מרוכז (הכל)", pt, ui.ButtonSet.OK_CANCEL); if (res.getSelectedButton() !== ui.Button.OK) return; let input = res.getResponseText().trim(), targetEmail = input, targetName = input, choice = parseInt(input); if (!isNaN(choice) && choice >= 1 && choice <= emails.length) { targetEmail = emails[choice - 1].email; targetName = emails[choice - 1].name; } else if (!input.includes("@")) { return ui.alert("⚠️ שגיאה", "אנא בחר מספר תקין מהרשימה או הזן כתובת מייל חוקית.", ui.ButtonSet.OK); } let html = "<div dir='rtl' style='font-family: Arial;'><h2>📊 דוח חוסרים מלא - כל המערכת</h2><p>שלום " + targetName + ", להלן ריכוז של כל החוסרים הפתוחים כעת במערכת ההפקה (" + openItems.length + " פריטים):</p><table border='1' cellpadding='5' style='border-collapse: collapse; width: 100%; text-align: right;'><tr style='background-color:#f8fafc;'><th style='padding: 8px;'>קטגוריה</th><th style='padding: 8px;'>פרויקט</th><th style='padding: 8px;'>דמות</th><th style='padding: 8px;'>שחקן</th><th style='padding: 8px;'>טקסט חסר</th></tr>"; openItems.sort((a, b) => a[1].localeCompare(b[1]) || a[2].localeCompare(b[2])); openItems.forEach(i => html += "<tr><td style='padding: 8px;'>" + i[1] + "</td><td style='padding: 8px;'>" + i[2] + "</td><td style='padding: 8px;'><b>" + i[3] + "</b></td><td style='padding: 8px;'>" + i[4] + "</td><td style='padding: 8px; font-size: 13px;'>" + i[5] + "</td></tr>"); html += "</table><br><p style='font-size:14px; color:#555;'>בברכה,<br><b>מערכת ניהול הפקות צאצאינו</b></p></div>"; MailApp.sendEmail({ to: targetEmail, subject: "🚨 דוח חוסרים מרוכז: כל המערכת", htmlBody: html }); ui.alert("✅ נשלח בהצלחה!", "הדוח נשלח ל-" + targetEmail, ui.ButtonSet.OK); }
function sendReportByActor() { generateMissingReport("actor"); } function sendReportByCharacter() { generateMissingReport("character"); } function sendReportByCategory() { generateMissingReport("category"); } function sendReportByProject() { generateMissingReport("project"); }
function generateMissingReport(filterType) { const ui = SpreadsheetApp.getUi(), ms = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME_MISSING); if (!ms) return; const data = ms.getDataRange().getValues(); let fIdx = -1, pTitle = ""; if (filterType === "actor") { fIdx = 4; pTitle = "שחקן:"; } else if (filterType === "character") { fIdx = 3; pTitle = "דמות:"; } else if (filterType === "category") { fIdx = 1; pTitle = "קטגוריה:"; } else if (filterType === "project") { fIdx = 2; pTitle = "פרויקט:"; } let openItems = data.slice(1).filter(r => r[6] === "חסר" || r[6] === ""), uniq = [...new Set(openItems.map(r => r[fIdx]).filter(v => v !== ""))]; if (uniq.length === 0) return ui.alert("✅ נקי", "אין חוסרים פתוחים.", ui.ButtonSet.OK); const res = ui.prompt("דוח", pTitle + "\n\n💡 בחר מתוך:\n" + uniq.join(" | "), ui.ButtonSet.OK_CANCEL); if (res.getSelectedButton() !== ui.Button.OK) return; let match = openItems.filter(r => r[fIdx].toString().trim() === res.getResponseText().trim()); if (match.length === 0) return ui.alert("⚠️ אין תוצאות", "", ui.ButtonSet.OK); let html = "<div dir='rtl' style='font-family: Arial;'><h2>📊 דוח - " + res.getResponseText() + "</h2><table border='1' cellpadding='5'><tr><th>קטגוריה</th><th>פרויקט</th><th>דמות</th><th>שחקן</th><th>טקסט</th></tr>"; match.forEach(i => html += "<tr><td>" + i[1] + "</td><td>" + i[2] + "</td><td><b>" + i[3] + "</b></td><td>" + i[4] + "</td><td>" + i[5] + "</td></tr>"); html += "</table></div>"; MailApp.sendEmail({ to: "yosiglr2@gmail.com", subject: "דוח חוסרים: " + res.getResponseText(), htmlBody: html }); ui.alert("✅ נשלח!"); }

// --- דוחות יומיים ומתוזמנים ---
function sendDailyCompletedMissingReport() {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID), sheets = [ss.getSheetByName(CONFIG.SHEET_NAME_MISSING), ss.getSheetByName('ארכיון חוסרים')], todayStr = formatDate(new Date()), completedToday = [];
    sheets.forEach(function(sheet) {
      if (!sheet) return; var lastRow = sheet.getLastRow(); if (lastRow < 2) return;
      var data = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
      data.forEach(function(row) { if (row[6] === 'הושלם' && formatDate(row[7]) === todayStr) completedToday.push({ project: row[2], role: row[3], actor: row[4], text: row[5] }); });
    });
    if (completedToday.length === 0) return; 
    var uniqueKeys = new Set(), uniqueCompleted = []; completedToday.forEach(function(item) { var key = item.project + "_" + item.role + "_" + item.text; if (!uniqueKeys.has(key)) { uniqueKeys.add(key); uniqueCompleted.push(item); } });
    var htmlBody = '<div dir="rtl" style="font-family: Arial, sans-serif; text-align: right; color: #333;"><p style="font-size: 16px;">שלום <b>ל. שפיגלר</b>,</p><p style="font-size: 15px;">להלן ריכוז של <b>' + uniqueCompleted.length + '</b> חוסרים שהושלמו ועודכנו במערכת היום:</p><table style="width: 100%; border-collapse: collapse; text-align: right; border: 1px solid #e2e8f0; margin-top: 15px;"><tr style="background-color: #f0fdf4;"><th style="padding: 12px; border: 1px solid #cbd5e1; color: #15803d;">פרויקט</th><th style="padding: 12px; border: 1px solid #cbd5e1; color: #15803d;">דמות</th><th style="padding: 12px; border: 1px solid #cbd5e1; color: #15803d;">שחקן</th><th style="padding: 12px; border: 1px solid #cbd5e1; color: #15803d;">טקסט שהושלם</th></tr>';
    uniqueCompleted.forEach(function(item) { htmlBody += '<tr><td style="padding: 12px; border: 1px solid #cbd5e1;">' + item.project + '</td><td style="padding: 12px; border: 1px solid #cbd5e1;">' + item.role + '</td><td style="padding: 12px; border: 1px solid #cbd5e1;"><strong>' + item.actor + '</strong></td><td style="padding: 12px; border: 1px solid #cbd5e1; font-size: 13px;">' + item.text + '</td></tr>'; }); htmlBody += '</table><br><p style="font-size: 15px;">בברכה,<br><b>צוות ניהול הפקה</b></p></div>';
    MailApp.sendEmail({ to: "7116785@gmail.com", subject: "✅ דו\"ח השלמות יומי: " + uniqueCompleted.length + " חוסרים הושלמו היום", htmlBody: htmlBody });
  } catch(e) {}
}

function sendDailyReminders() {
  try {
    var projects = getProjects(), tomorrow = new Date(); tomorrow.setDate(tomorrow.getDate() + 1); var tomorrowStr = formatDate(tomorrow), tasksByUser = {};
    projects.forEach(function(p) { if (p.currentStage >= 11) return; var nextStageObj = p.stages.find(function(s) { return !s.done; }); if (!nextStageObj || !nextStageObj.deadline) return; var parts = nextStageObj.name.split(/ — | - /), cleanStageName = parts[0].trim(), responsibleName = parts.length > 1 ? parts[1].trim() : "צוות", email = globalEmailMap[responsibleName]; if (!email) return; if (!tasksByUser[email]) tasksByUser[email] = { name: responsibleName, tasks: [] }; tasksByUser[email].tasks.push({ category: p.category, projectName: p.name, stageName: cleanStageName, deadline: nextStageObj.deadline, isTomorrow: (nextStageObj.deadline === tomorrowStr) }); });
    for (var email in tasksByUser) { var userObj = tasksByUser[email], tomorrowTasks = userObj.tasks.filter(function(t) { return t.isTomorrow; }); if (tomorrowTasks.length === 0) continue; var mainTask = tomorrowTasks[0], otherTasks = userObj.tasks.filter(function(t) { return t !== mainTask; }); var subject = "⏳ תזכורת יעד: קובץ " + mainTask.projectName + " ממתין ל" + mainTask.stageName; var htmlBody = '<div dir="rtl" style="font-family: Arial, sans-serif; text-align: right;"><p>שלום <b>' + userObj.name + '</b>,</p><p>להזכירך כי קובץ <b>' + mainTask.category + ' - ' + mainTask.projectName + '</b> ממתין ל<b>' + mainTask.stageName + '</b>. תאריך היעד הוא מחר. נא לטפל בהקדם.</p><p>בברכה,<br>צוות ניהול הפקה</p>'; if (otherTasks.length > 0) { htmlBody += '<hr style="border: 0; border-top: 1px solid #ccc; margin: 30px 0 20px 0;"><h3 style="color: #4f46e5; font-size: 16px;">פרויקטים נוספים הממתינים לטיפולך:</h3><table style="width: 100%; border-collapse: collapse; text-align: right; border: 1px solid #e2e8f0;"><tr style="background-color: #f8fafc;"><th style="padding: 12px; border: 1px solid #e2e8f0; color: #64748b;">קטגוריה</th><th style="padding: 12px; border: 1px solid #e2e8f0; color: #64748b;">שם הפרויקט</th><th style="padding: 12px; border: 1px solid #e2e8f0; color: #64748b;">תאריך יעד</th><th style="padding: 12px; border: 1px solid #e2e8f0; color: #64748b;">שלב</th></tr>'; otherTasks.forEach(function(task) { var dateColor = task.isTomorrow ? 'color: #dc2626; font-weight: bold;' : ''; htmlBody += '<tr><td style="padding: 12px; border: 1px solid #e2e8f0;">' + task.category + '</td><td style="padding: 12px; border: 1px solid #e2e8f0;"><strong>' + task.projectName + '</strong></td><td style="padding: 12px; border: 1px solid #e2e8f0; ' + dateColor + '">' + (task.deadline || '-') + '</td><td style="padding: 12px; border: 1px solid #e2e8f0;">' + task.stageName + '</td></tr>'; }); htmlBody += '</table>'; } htmlBody += '</div>'; MailApp.sendEmail({ to: email, subject: subject, htmlBody: htmlBody }); }
  } catch(e) {}
}

function sendManualRemindersForStage(stageNum) {
  try {
    var projects = getProjects(), pendingProjects = projects.filter(function(p) { return p.currentStage === parseInt(stageNum); }); if (pendingProjects.length === 0) return { success: false, message: 'אין פרויקטים שממתינים כעת בשלב ' + stageNum }; var tasksByUser = {};
    pendingProjects.forEach(function(p) { var nextStageObj = p.stages.find(function(s) { return !s.done; }); if (!nextStageObj) return; var parts = nextStageObj.name.split(/ — | - /), cleanStageName = parts[0].trim(), responsibleName = parts.length > 1 ? parts[1].trim() : "צוות", email = globalEmailMap[responsibleName]; if (!email) return; if (!tasksByUser[email]) tasksByUser[email] = { name: responsibleName, tasks: [] }; tasksByUser[email].tasks.push({ category: p.category, projectName: p.name, stageName: cleanStageName, deadline: nextStageObj.deadline || 'לא הוגדר', urgency: p.urgency }); });
    var emailsSent = 0;
    for (var email in tasksByUser) { var userObj = tasksByUser[email]; if (userObj.tasks.length === 0) continue; var htmlBody = '<div dir="rtl" style="font-family: Arial, sans-serif; text-align: right; color: #333;"><p style="font-size: 16px;">שלום <b>' + userObj.name + '</b>,</p><p style="font-size: 15px;">מצורפת רשימת הפרויקטים הממתינים לטיפולך בשלב <b>' + userObj.tasks[0].stageName + '</b>:</p><table style="width: 100%; border-collapse: collapse; text-align: right; border: 1px solid #e2e8f0; margin-top: 15px;"><tr style="background-color: #f1f5f9;"><th style="padding: 12px; border: 1px solid #cbd5e1; color: #475569;">קטגוריה</th><th style="padding: 12px; border: 1px solid #cbd5e1; color: #475569;">שם הפרויקט</th><th style="padding: 12px; border: 1px solid #cbd5e1; color: #475569;">תאריך יעד</th><th style="padding: 12px; border: 1px solid #cbd5e1; color: #475569;">סטטוס</th></tr>'; userObj.tasks.forEach(function(task) { var rowStyle = "", statusText = ""; if (task.urgency === 'urgent') { rowStyle = "color: #dc2626; font-weight: bold; background-color: #fef2f2;"; statusText = "דחוף"; } else if (task.urgency === 'warning') { rowStyle = "color: #b45309; font-weight: bold; background-color: #fffbeb;"; statusText = "ממתין"; } else { rowStyle = "color: #15803d; font-weight: bold; background-color: #f0fdf4;"; statusText = "תקין"; } htmlBody += '<tr style="' + rowStyle + '"><td style="padding: 12px; border: 1px solid #cbd5e1;">' + task.category + '</td><td style="padding: 12px; border: 1px solid #cbd5e1;">' + task.projectName + '</td><td style="padding: 12px; border: 1px solid #cbd5e1;">' + task.deadline + '</td><td style="padding: 12px; border: 1px solid #cbd5e1;">' + statusText + '</td></tr>'; }); htmlBody += '</table><br><p style="font-size: 15px;">בברכה,<br><b>צוות ניהול הפקה</b></p></div>'; MailApp.sendEmail({ to: email, subject: "תזכורת: פרוייקטים בהמתנה", htmlBody: htmlBody }); emailsSent++; } return { success: true, message: 'התזכורת נשלחה בהצלחה (' + emailsSent + ' מיילים נשלחו)' };
  } catch (e) { return { success: false, message: 'שגיאה בשליחת התזכורות: ' + e.message }; }
}

function setupSmartSchedule() { var triggers = ScriptApp.getProjectTriggers(); for (var i = 0; i < triggers.length; i++) if (triggers[i].getHandlerFunction() === 'sendDailyReminders') ScriptApp.deleteTrigger(triggers[i]); [ScriptApp.WeekDay.SUNDAY, ScriptApp.WeekDay.MONDAY, ScriptApp.WeekDay.TUESDAY, ScriptApp.WeekDay.WEDNESDAY, ScriptApp.WeekDay.THURSDAY, ScriptApp.WeekDay.FRIDAY].forEach(function(day) { ScriptApp.newTrigger('sendDailyReminders').timeBased().onWeekDay(day).atHour(14).create(); }); ScriptApp.newTrigger('sendDailyReminders').timeBased().onWeekDay(ScriptApp.WeekDay.SATURDAY).atHour(22).create(); }

// ==========================================================================
// פונקציית OnEdit - ניהול קידום שלבים ישירות מגיליון האקסל (המעודכנת)
// ==========================================================================
function sendAutomatedEmail(e) {
  var sheet = e.range.getSheet();
  var range = e.range;
  var col = range.getColumn();
  var row = range.getRow();
  
  var masterSwitchCell = sheet.getRange("C2");
  var statusCell = sheet.getRange("D2");       
  
  if (sheet.getName() !== CONFIG.SHEET_NAME_MAIN || row < 3) return;
  
  var checkboxColumns = [6, 9, 12, 15, 18, 22, 25, 28, 31, 34];
  var checkboxIdx = checkboxColumns.indexOf(col);
  if (checkboxIdx === -1) return; 

  var stageNum = checkboxIdx + 1;
  var timestampCell = sheet.getRange(row, col + 2); 

  if (e.value == "FALSE") {
    timestampCell.clearContent();
    statusCell.setValue("↩️ בוטל (שלב " + stageNum + ")");
    SpreadsheetApp.flush();
    return;
  }
  if (e.value !== "TRUE") return;

  for (var i = 20; i > 0; i--) {
    statusCell.setValue("⏳ " + i + " שנ' (שלב " + stageNum + ")");
    SpreadsheetApp.flush();
    Utilities.sleep(1000); 
    if (sheet.getRange(row, col).getValue() !== true) {
      statusCell.setValue("❌ בוטל (שלב " + stageNum + ")");
      SpreadsheetApp.flush();
      return; 
    }
  }

  timestampCell.setValue(new Date());
  statusCell.setValue("📅 תאריך עודכן (" + stageNum + ")");
  SpreadsheetApp.flush();

  var masterSwitch = masterSwitchCell.getDisplayValue().trim();
  if (masterSwitch !== "פעיל") {
    statusCell.setValue("⏸️ אוטומציה כבויה");
    SpreadsheetApp.flush();
    return;
  }

  try {
    statusCell.setValue("📧 מכין מייל...");
    SpreadsheetApp.flush();

    var categoryName = sheet.getRange(row, CONFIG.COLS.CATEGORY).getValue(); 
    var projectName = sheet.getRange(row, CONFIG.COLS.PROJECT).getValue();  
    var sentDate = sheet.getRange(row, CONFIG.COLS.SEND_DATE).getDisplayValue(); 
    var currentStage = sheet.getRange(2, col).getValue(); 
    
    var nextCol = (col === 18) ? 22 : (col === 34 ? null : col + 3);
    var nextStageInfo = nextCol ? sheet.getRange(2, nextCol).getValue() : "סיום הפקה";
    var nextResponsible = "צוות";
    
    if (nextStageInfo.indexOf(" - ") > -1) {
      nextResponsible = nextStageInfo.split(" - ")[1].trim();
    } else {
      nextStageInfo = "סיום הפקה";
    }
    
    var recipientEmail = globalEmailMap[nextResponsible] || "yosiglr2@gmail.com";
    var subject = "🚀 עדכון הפקה: " + projectName;
    
    var htmlBody = 
      '<div dir="rtl" style="font-family: Arial, sans-serif; text-align: right; border: 1px solid #3498db; padding: 20px; border-radius: 8px;">' +
        '<p>שלום <b>' + nextResponsible + '</b>,</p>' +
        '<p>הסיפור <b>' + projectName + '</b> מקטגוריה <b>' + categoryName + '</b> שמיועד לתאריך <b>' + sentDate + '</b> ' +
        'עבר משלב <b>' + currentStage + '</b> לשלב <b>' + nextStageInfo + '</b>.</p>' +
        '<p><b>ממתינים לעדכון.</b></p>';

    // --- הוספת טבלת החוסרים למייל ללא עצירת הפעולה ---
    var shortagesValue = sheet.getRange(row, CONFIG.COLS.MISSING_MARK).getValue();
    var hasMissing = (shortagesValue === true || String(shortagesValue).toUpperCase() === "TRUE");

    if (hasMissing) {
      var allMissing = getMissingAudio();
      var projectMissing = allMissing.filter(function(m) { return m.project === projectName && m.status !== 'הושלם'; });
      
      if (projectMissing.length > 0) {
        htmlBody += '<div style="margin-top: 20px; padding: 15px; background-color: #fef2f2; border-right: 4px solid #ef4444; border-radius: 4px;">';
        htmlBody += '<h3 style="color: #b91c1c; margin-top: 0; font-size: 16px;">⚠️ שים לב: בפרויקט זה ישנם חוסרים פעילים!</h3>';
        htmlBody += '<table style="width: 100%; border-collapse: collapse; text-align: right; border: 1px solid #fca5a5;">';
        htmlBody += '<tr style="background-color: #fee2e2;"><th style="padding: 8px; border: 1px solid #fca5a5; color: #991b1b;">דמות</th><th style="padding: 8px; border: 1px solid #fca5a5; color: #991b1b;">שחקן</th><th style="padding: 8px; border: 1px solid #fca5a5; color: #991b1b;">טקסט חסר</th></tr>';
        
        projectMissing.forEach(function(m) {
          htmlBody += '<tr>';
          htmlBody += '<td style="padding: 8px; border: 1px solid #fca5a5;">' + m.role + '</td>';
          htmlBody += '<td style="padding: 8px; border: 1px solid #fca5a5;"><strong>' + m.actor + '</strong></td>';
          htmlBody += '<td style="padding: 8px; border: 1px solid #fca5a5; font-size: 13px;">' + m.text + '</td>';
          htmlBody += '</tr>';
        });
        
        htmlBody += '</table></div>';
      }
    }

    htmlBody += '<hr style="border: 0; border-top: 1px solid #eee; margin: 20px 0;">' +
        '<p style="font-size: 11px; color: #999;">הודעה אוטומטית ממערכת ניהול הפקה</p>' +
      '</div>';

    MailApp.sendEmail({ to: recipientEmail, subject: subject, htmlBody: htmlBody });
    
    statusCell.setValue("✅ נשלח ל-" + nextResponsible);
    SpreadsheetApp.flush();
    
  } catch (error) {
    statusCell.setValue("🏮 שגיאה בשליחה");
    SpreadsheetApp.flush();
  }
}