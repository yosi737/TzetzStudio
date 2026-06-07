// ==========================================================================
// 6. מנהל הקלטות, ניתוח תסריטים (AI), עיצוב דוקס ואכלוס מסד נתונים
// ==========================================================================

function prepareScriptForRecording(rowIndex, projectName, categoryName) {
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    
    // 1. איתור קובץ התסריט בדרייב
    var docId = getFileIdFromMemory(projectName, ss);
    if (!docId) {
      var matches = searchInIndex(projectName);
      if (matches.length > 0) docId = matches[0].id;
      else throw new Error("לא נמצא קובץ תסריט לאיתור אוטומטי באינדקס.");
    }
    
    var file = DriveApp.getFileById(docId);
    if (file.getMimeType() === MimeType.MICROSOFT_WORD) throw new Error("הקובץ בפורמט Word. המערכת תומכת ב-Google Docs בלבד עבור כתיבת קודים. אנא המר את הקובץ.");
    var doc = DocumentApp.openById(docId);
    var fullText = doc.getBody().getText();
    
    // 2. משיכת נתונים היסטוריים (לצוות שבע או קטגוריות אחרות)
    var dbActors = getActorsDataByCategory(categoryName, ss);
    var existingCodesStr = JSON.stringify(dbActors.mapping);
    var maxCode = dbActors.maxCode > 0 ? dbActors.maxCode + 1 : 100;
    
    // 3. יצירת הפרומפט ופנייה ל-Gemini
    var prompt = "אתה עורך תסריטים קוליים. לפניך תסריט. המטרה שלך היא לנתח את הדמויות המדברות.\n" +
                 "חוקים:\n" +
                 "1. זהה דמויות. כל פיסקה מתחילה בשם הדמות בסגנון 'אבא:'.\n" +
                 "2. נתח כפילויות ואחד שמות דומים (למשל שלוימי ושלומי).\n" +
                 "3. הקצה קוד לכל דמות. שים לב! אלו הקודים והדמויות שכבר קיימים במערכת לקטגוריה זו: " + existingCodesStr + "\n" +
                 "אם הדמות קיימת ברשימה, חובה לתת לה את הקוד הקיים שלה. אם זו דמות חדשה, המצא לה קוד חדש שאינו ברשימה, החל מהמספר " + maxCode + " ומעלה.\n" +
                 "4. ספור כמה פסקאות הדמות מדברת בסך הכל, ובאילו פרקים (אם יש כותרות 'פרק X').\n" +
                 "החזר אך ורק אובייקט JSON חוקי (בלי טקסט נוסף או פסקאות) במבנה הבא:\n" +
                 '{ "characters": [ { "unifiedName": "שם מאוחד", "aliases": ["שם1", "שם2"], "code": "קוד", "paragraphsCount": 10, "chapters": ["פרק 1"] } ] }';
    
    var aiResponse = callGeminiAPI(prompt, fullText);
    var mappingData = parseGeminiJSON(aiResponse);
    if (!mappingData || !mappingData.characters) throw new Error("ה-AI לא הצליח להחזיר מבנה נתונים תקין.");
    
    // 4. עיבוד המסמך: שתילת קודים, יצירת כותרות ומעברי עמוד
    applyFormattingAndCodesToDoc(doc, mappingData.characters);
    
    // 5. אכלוס מסד הנתונים החדש "מעקב הקלטות"
    updateRecordingsSheet(projectName, categoryName, mappingData.characters, ss);
    
    return { success: true, message: "התסריט נותח, עבר עיצוב וקודד בהצלחה! הנתונים מחכים בחדר הקלטות." };
    
  } catch (e) {
    return { success: false, message: e.message };
  }
}

// --- פונקציות עזר ממוקדות למנהל ההקלטות ---

function getActorsDataByCategory(category, ss) {
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAME_ACTORS);
  var data = sheet.getDataRange().getValues();
  var mapping = {}, maxCode = 0;
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === category) {
      var charName = data[i][2].toString().trim();
      var code = parseInt(data[i][5]);
      if (!isNaN(code)) {
        mapping[charName] = code;
        if (code > maxCode) maxCode = code;
      }
    }
  }
  return { mapping: mapping, maxCode: maxCode };
}

function callGeminiAPI(systemPrompt, scriptText) {
  var payload = {
    "contents": [{
      "parts": [
        { "text": systemPrompt },
        { "text": "התסריט לניתוח:\n" + scriptText.substring(0, 80000) } 
      ]
    }],
    "generationConfig": { "temperature": 0.1 }
  };
  
  var options = {
    "method": "post",
    "contentType": "application/json",
    "payload": JSON.stringify(payload),
    "muteHttpExceptions": true
  };
  
  var response = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key=" + CONFIG.GEMINI_API_KEY, options);
  var json = JSON.parse(response.getContentText());
  if (json.candidates && json.candidates[0]) return json.candidates[0].content.parts[0].text.trim();
  throw new Error("תקלה בתקשורת מול AI.");
}

function parseGeminiJSON(rawText) {
  try {
    // מנקה את התגים של ג'ימיני בצורה בטוחה כדי למנוע שגיאות בעורך גוגל
    var cleanText = rawText.replace(new RegExp('```json', 'gi'), '').replace(new RegExp('```', 'g'), '').trim();
    return JSON.parse(cleanText);
  } catch(e) {
    throw new Error("הפלט של ה-AI אינו בפורמט JSON תקין.");
  }
}

function applyFormattingAndCodesToDoc(doc, characters) {
  var body = doc.getBody();
  var paragraphs = body.getParagraphs();
  var chaptersFound = [];
  
  var charDict = {};
  characters.forEach(function(c) {
    charDict[c.unifiedName.trim()] = c.code;
    if (c.aliases) { c.aliases.forEach(function(alias) { charDict[alias.trim()] = c.code; }); }
  });
  
  for (var i = 0; i < paragraphs.length; i++) {
    var p = paragraphs[i];
    var text = p.getText().trim();
    if (!text) continue;
    
    var chapterMatch = text.match(/^(פרק\s*[א-ת0-9]+)/i);
    if (chapterMatch && text.length < 50 && !text.includes(":")) {
      if (i > 0) p.insertPageBreakBefore(); 
      p.setHeading(DocumentApp.ParagraphHeading.HEADING1);
      chaptersFound.push(chapterMatch[1]);
      continue;
    }
    
    var dialogMatch = text.match(/^([א-ת\s]+):\s*(.*)/);
    if (dialogMatch) {
      // מנקה כוכביות וקווים תחתונים בצורה בטוחה
      var rawName = dialogMatch[1].trim().replace(/[*_]/g, '');
      var dialogContent = dialogMatch[2];
      
      // משתמש ב-Unicode כדי למנוע קריסת עורך
      if (/^\d+\s*[-\u2013]\s*/.test(rawName)) continue;
      
      var foundCode = charDict[rawName] || null;
      if (foundCode) {
        // מגן מפני תווים מיוחדים בשם לפני החלפה
        var escapedName = dialogMatch[1].replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        p.replaceText("^" + escapedName + ":", foundCode + " - " + rawName + ":");
      }
    }
  }
  
  body.appendPageBreak();
  body.appendParagraph("מקרא דמויות להקלטה").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  var tableCells = [["קוד", "שם דמות", "פסקאות"]];
  characters.forEach(function(c) { tableCells.push([c.code.toString(), c.unifiedName, c.paragraphsCount.toString()]); });
  body.appendTable(tableCells);
  
  doc.saveAndClose();
}

function updateRecordingsSheet(projectName, categoryName, characters, ss) {
  var sheet = ss.getSheetByName("מעקב הקלטות");
  if (!sheet) return;
  
  var data = sheet.getDataRange().getValues();
  var rowsToDelete = [];
  for (var i = data.length - 1; i >= 1; i--) {
    if (data[i][1] === projectName) rowsToDelete.push(i + 1);
  }
  rowsToDelete.forEach(function(r) { sheet.deleteRow(r); });
  
  var dbSheet = ss.getSheetByName(CONFIG.SHEET_NAME_ACTORS);
  characters.forEach(function(c) {
    var chaptersStr = c.chapters ? c.chapters.join(", ") : "כללי";
    var actorName = getActorFromDB(categoryName, c.unifiedName, c.code.toString(), dbSheet) || "טרם שובץ";
    
    sheet.appendRow([categoryName, projectName, chaptersStr, c.code, c.unifiedName, actorName, c.paragraphsCount, "ממתין"]);
  });
}