// ==========================================================================
// 2. תקשורת מול האפליקציה (Web App), ראוטינג וניהול השלבים
// ==========================================================================

function onOpen() {
  const ui = SpreadsheetApp.getUi(), menu = ui.createMenu("🔍 מנהל חוסרים");
  menu.addItem("🔍 סרוק חוסרים מבוסס {{ }} (שורה נוכחית)", "startMissingAudioScan")
      .addItem("🚀 לוח סריקה מרובה (Batch)", "openBatchScannerUI")
      .addItem("✍️ דיווח חוסר ידני (תפקיד שלם בודד)", "reportManualRole")
      .addItem("📑 דיווח חוסר ידני מרובה (דרך חלון לבחירה)", "openManualMultiUI")
      .addSeparator()
      .addItem("🔄 אולץ רענון מסכים לכל המשתמשים", "forceClientsRefresh")
      .addSeparator();
  const reportsMenu = ui.createMenu("📊 שליחת דוחות (מייל)")
      .addItem("📋 שלח דוח חוסרים מלא (כל הפרויקטים)", "sendFullMissingReport")
      .addSeparator()
      .addItem("👤 שלח דוח לפי שחקן", "sendReportByActor")
      .addItem("🎭 שלח דוח לפי דמות/תפקיד", "sendReportByCharacter")
      .addItem("📁 שלח דוח לפי קטגוריה", "sendReportByCategory")
      .addItem("🎬 שלח דוח לפי פרויקט", "sendReportByProject");
  menu.addSubMenu(reportsMenu).addSeparator().addItem("🔄 סנכרן אינדקס דרייב כעת", "syncDriveToSheetManual").addToUi();
}

function forceClientsRefresh() {
  var newVersion = new Date().getTime().toString();
  PropertiesService.getScriptProperties().setProperty('APP_VERSION', newVersion);
  SpreadsheetApp.getUi().alert('✅ עודכן!', 'המערכת סומנה כמשודרגת. כל המסכים הפתוחים ידרשו כעת רענון אוטומטי (תוך חצי דקה).', SpreadsheetApp.getUi().ButtonSet.OK);
}

function doGet(e) {
  var page = 'Index'; 
  if (e && e.parameter && e.parameter.page) page = e.parameter.page;
  if (page === 'monitor') return HtmlService.createHtmlOutputFromFile('Monitor').setTitle('מעקב פרוייקטים | אולפן צאצאינו').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL).addMetaTag('viewport', 'width=device-width, initial-scale=1');
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('אולפן הפקות | מרכז שליטה').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getAllDashboardData() {
  try { 
    return { 
      appVersion: PropertiesService.getScriptProperties().getProperty('APP_VERSION') || "1.0",
      projects: getProjects(), 
      missing: getMissingAudio(), 
      actors: getActors() 
    }; 
  } 
  catch (e) { throw new Error("שגיאה במשיכת נתונים מרוכזת: " + e.message); }
}

function getProjects() {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID), sheet = ss.getSheetByName(CONFIG.SHEET_NAME_MAIN);
    if (!sheet) return [];
    var lastRow = sheet.getLastRow(); if (lastRow < 3) return [];
    var maxCol = sheet.getLastColumn(), data = sheet.getRange(3, 1, lastRow - 2, maxCol).getValues(), projects = [];

    data.forEach(function(row, i) {
      var name = row[CONFIG.COLS.PROJECT - 1]; if (!name || name.toString().trim() === '') return; 
      var cancelled = (CONFIG.COLS.CANCELLED - 1 < maxCol) ? row[CONFIG.COLS.CANCELLED - 1] : false;
      if (cancelled === true || cancelled === 'TRUE' || cancelled === 'בוטל') return;

      var stages = STAGE_COLS.map(function(s) {
        var val = (s.done - 1 < maxCol) ? row[s.done - 1] : false, done = (val === true || val === 'TRUE' || val === 'V' || val === 'v');
        return { num: s.num, name: s.name, done: done, deadline: formatDate((s.deadline - 1 < maxCol) ? row[s.deadline - 1] : ''), actual: formatDate((s.actual - 1 < maxCol) ? row[s.actual - 1] : '') };
      });

      var nextStageObj = stages.find(function(s) { return !s.done; }), currentStage = nextStageObj ? nextStageObj.num : 11;
      var deadline = (CONFIG.COLS.DEADLINE - 1 < maxCol) ? row[CONFIG.COLS.DEADLINE - 1] : '', sendDate = (CONFIG.COLS.SEND_DATE - 1 < maxCol) ? row[CONFIG.COLS.SEND_DATE - 1] : '';
      projects.push({ rowIndex: i + 3, category: (CONFIG.COLS.CATEGORY - 1 < maxCol) ? row[CONFIG.COLS.CATEGORY - 1] : '', name: name.toString().trim(), deadline: formatDate(deadline), sendDate: formatDate(sendDate), driveLink: (CONFIG.COLS.LINK - 1 < maxCol) ? row[CONFIG.COLS.LINK - 1] : '', stages: stages, currentStage: currentStage, progress: currentStage === 11 ? 100 : Math.round(((currentStage - 1) / 10) * 100), urgency: calcUrgency(deadline, currentStage) });
    });

    projects.sort(function(a, b) {
      var order = { urgent: 0, warning: 1, ok: 2, done: 3 };
      if (order[a.urgency] !== order[b.urgency]) return order[a.urgency] - order[b.urgency];
      var dateA = a.deadline ? new Date(a.deadline.split('/').reverse().join('-')) : new Date(2100,1,1);
      var dateB = b.deadline ? new Date(b.deadline.split('/').reverse().join('-')) : new Date(2100,1,1);
      return dateA - dateB;
    });
    return projects;
  } catch (e) { throw new Error("שגיאה במשיכת פרויקטים: " + e.message); }
}

function getMissingAudio() {
  try {
    var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_NAME_MISSING);
    if (!sheet) return []; var lastRow = sheet.getLastRow(); if (lastRow < 2) return [];
    var colsToFetch = Math.min(sheet.getLastColumn(), 7); if (colsToFetch < 3) return []; 
    var data = sheet.getRange(2, 1, lastRow - 1, colsToFetch).getValues(), items = [];
    data.forEach(function(row, i) {
      if (!row[2] || row[2].toString().trim() === '') return;
      items.push({ rowIndex: i + 2, date: formatDate(row[0]), category: row[1], project: row[2], role: row[3], actor: row[4], text: row[5], status: row[6] });
    });
    return items;
  } catch (e) { return []; }
}

function getActors() {
  try {
    var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_NAME_ACTORS);
    if (!sheet) return []; var lastRow = sheet.getLastRow(); if (lastRow < 2) return [];
    var colsToFetch = Math.min(sheet.getLastColumn(), 6); if (colsToFetch < 4) return [];
    var data = sheet.getRange(2, 1, lastRow - 1, colsToFetch).getValues(), actors = [];
    data.forEach(function(row) {
      if (!row[3] || row[3].toString().trim() === '') return;
      actors.push({ category: row[0], project: row[1], role: row[2], actor: row[3], permanent: row[4] });
    });
    return actors;
  } catch (e) { return []; }
}

function getSystemStatus() { return { isActive: (SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_NAME_MAIN).getRange("C2").getDisplayValue().trim() === "פעיל") }; }

function toggleSystemSwitch(isActive) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_NAME_MAIN), val = isActive ? "פעיל" : "כבוי";
  sheet.getRange("C2").setValue(val); sheet.getRange("D2").setValue("מתג שונה ל-" + val + " מהממשק"); return { success: true, status: val };
}

function forceSetStage(rowIndex, targetNum) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID), sheet = ss.getSheetByName(CONFIG.SHEET_NAME_MAIN), rowValues = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0];
    targetNum = parseInt(targetNum);
    for (var i = 0; i < STAGE_COLS.length; i++) {
      var stage = STAGE_COLS[i], colDone = stage.done, colDate = stage.actual;
      if (stage.num <= targetNum) {
        sheet.getRange(rowIndex, colDone).setValue(true); if (!rowValues[colDate - 1]) sheet.getRange(rowIndex, colDate).setValue(new Date());
      } else { sheet.getRange(rowIndex, colDone).setValue(false); sheet.getRange(rowIndex, colDate).clearContent(); }
    }
    SpreadsheetApp.flush(); return { success: true, message: (targetNum === 0) ? 'אופסו כל השלבים' : 'עודכן ידנית לשלב ' + targetNum };
  } catch(e) { return { success: false, message: e.message }; }
}

function advanceStage(rowIndex) {
  try {
    if (!rowIndex) throw new Error('לא התקבל אינדקס שורה');
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID), sheet = ss.getSheetByName(CONFIG.SHEET_NAME_MAIN);
    var maxCol = sheet.getLastColumn(); if (maxCol < 40) { sheet.insertColumnsAfter(maxCol, 40 - maxCol); maxCol = 40; }
    var rowValues = sheet.getRange(rowIndex, 1, 1, maxCol).getValues()[0], projectNameFromSheet = rowValues[CONFIG.COLS.PROJECT - 1], nextStage = null;

    for (var i = 0; i < STAGE_COLS.length; i++) {
      var val = rowValues[STAGE_COLS[i].done - 1];
      if (!(val === true || val === 'TRUE' || val === 'V' || val === 'v')) { nextStage = STAGE_COLS[i]; break; }
    }

    if (!nextStage) return { success: false, message: 'כל השלבים כבר הושלמו!' };
    var col = nextStage.done, stageNum = nextStage.num, statusCell = sheet.getRange("D2"), timestampCell = sheet.getRange(rowIndex, col + 2); 

    sheet.getRange(rowIndex, col).setValue(true); SpreadsheetApp.flush();

    for (var i = 20; i > 0; i--) {
      statusCell.setValue("⏳ " + i + " שנ' (שלב " + stageNum + ")"); SpreadsheetApp.flush(); Utilities.sleep(1000); 
      if (sheet.getRange(rowIndex, col).getValue() !== true) {
        statusCell.setValue("❌ בוטל (שלב " + stageNum + ")"); timestampCell.clearContent(); SpreadsheetApp.flush();
        return { success: false, message: 'הפעולה בוטלה ידנית בגיליון האקסל.' }; 
      }
    }

    timestampCell.setValue(new Date()); statusCell.setValue("📅 תאריך עודכן (" + stageNum + ")"); SpreadsheetApp.flush();

    if (sheet.getRange("C2").getDisplayValue().trim() !== "פעיל") {
      statusCell.setValue("⏸️ אוטומציה כבויה"); SpreadsheetApp.flush(); return { success: true, message: 'השלב קודם, אך האוטומציה במצב כבוי.' };
    }

    statusCell.setValue("📧 מכין מייל..."); SpreadsheetApp.flush();

    var shortagesValue = sheet.getRange(rowIndex, CONFIG.COLS.MISSING_MARK).getValue(); 
    var hasMissing = (shortagesValue === true || String(shortagesValue).toUpperCase() === "TRUE");

    var categoryName = sheet.getRange(rowIndex, CONFIG.COLS.CATEGORY).getValue(), sentDate = sheet.getRange(rowIndex, CONFIG.COLS.SEND_DATE).getDisplayValue(), currentStage = sheet.getRange(2, col).getValue(); 
    var nextCol = (col === 18) ? 22 : (col === 34 ? null : col + 3), nextStageInfo = nextCol ? sheet.getRange(2, nextCol).getValue() : "סיום הפקה", nextResponsible = "צוות";
    if (nextStageInfo.indexOf(" - ") > -1) nextResponsible = nextStageInfo.split(" - ")[1].trim();
    
    var recipientEmail = globalEmailMap[nextResponsible] || "yosiglr2@gmail.com";
    var htmlBody = '<div dir="rtl" style="font-family: Arial; text-align: right; border: 1px solid #3498db; padding: 20px; border-radius: 8px;">' +
        '<p>שלום <b>' + nextResponsible + '</b>,</p>' +
        '<p>הסיפור <b>' + projectNameFromSheet + '</b> מקטגוריה <b>' + categoryName + '</b> שמיועד לתאריך <b>' + sentDate + '</b> ' +
        'עבר משלב <b>' + currentStage + '</b> לשלב <b>' + nextStageInfo + '</b>.</p>' +
        '<p><b>ממתינים לטיפולך.</b></p>';

    if (hasMissing) {
      var allMissing = getMissingAudio();
      var projectMissing = allMissing.filter(function(m) { return m.project === projectNameFromSheet && m.status !== 'הושלם'; });
      if (projectMissing.length > 0) {
        htmlBody += '<div style="margin-top: 20px; padding: 15px; background-color: #fef2f2; border-right: 4px solid #ef4444; border-radius: 4px;"><h3 style="color: #b91c1c; margin-top: 0; font-size: 16px;">⚠️ שים לב: בפרויקט זה ישנם חוסרים פעילים!</h3><table style="width: 100%; border-collapse: collapse; text-align: right; border: 1px solid #fca5a5;"><tr style="background-color: #fee2e2;"><th style="padding: 8px; border: 1px solid #fca5a5; color: #991b1b;">דמות</th><th style="padding: 8px; border: 1px solid #fca5a5; color: #991b1b;">שחקן</th><th style="padding: 8px; border: 1px solid #fca5a5; color: #991b1b;">טקסט חסר</th></tr>';
        projectMissing.forEach(function(m) { htmlBody += '<tr><td style="padding: 8px; border: 1px solid #fca5a5;">' + m.role + '</td><td style="padding: 8px; border: 1px solid #fca5a5;"><strong>' + m.actor + '</strong></td><td style="padding: 8px; border: 1px solid #fca5a5; font-size: 13px;">' + m.text + '</td></tr>'; });
        htmlBody += '</table></div>';
      }
    }
    htmlBody += '<hr style="border: 0; border-top: 1px solid #eee; margin: 20px 0;"><p style="font-size: 11px; color: #999;">הודעה אוטומטית ממערכת ניהול הפקה</p></div>';

    MailApp.sendEmail({ to: recipientEmail, subject: "🚀 עדכון הפקה: " + projectNameFromSheet, htmlBody: htmlBody });
    statusCell.setValue("✅ נשלח ל-" + nextResponsible); SpreadsheetApp.flush();
    return { success: true, message: 'השלב קודם בהצלחה והמייל נשלח ל-' + nextResponsible };

  } catch (error) { throw new Error("שגיאה בקידום השלב: " + error.message); }
}