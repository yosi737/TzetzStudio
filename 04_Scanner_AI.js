// ==========================================================================
// 4. מנוע סריקת ה-AI, המרת מסמכים וניתוב דמויות
// ==========================================================================

function startMissingAudioScan() {
  const ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActiveSpreadsheet(), sheet = ss.getActiveSheet();
  if (sheet.getName() !== CONFIG.SHEET_NAME_MAIN) return ui.alert("יש להריץ מתוך הגיליון הראשי.");
  const activeRow = sheet.getActiveCell().getRow(); if (activeRow === 1) return ui.alert("אנא בחר שורה תקינה.");
  if (sheet.getRange(activeRow, CONFIG.COLS.CANCELLED).getValue() === true) return ui.alert("הפרויקט מבוטל.");

  const rawCat = sheet.getRange(activeRow, CONFIG.COLS.CATEGORY).getValue(), projectName = sheet.getRange(activeRow, CONFIG.COLS.PROJECT).getValue(), directLink = sheet.getRange(activeRow, CONFIG.COLS.LINK).getValue(); 
  if (!projectName || !rawCat) return ui.alert("חסר שם פרויקט או קטגוריה.");
  const categoryName = getVerifiedCategory(rawCat, ui, ss); if (!categoryName) return; 

  try {
    let originalDocId = null;
    if (directLink && typeof directLink === 'string' && directLink.match(/[-\w]{25,}/)) originalDocId = directLink.match(/[-\w]{25,}/)[0];
    if (!originalDocId) originalDocId = getFileIdFromMemory(projectName, ss);
    if (!originalDocId) {
      let fileChosen = false, searchTerm = projectName;
      while (!fileChosen) {
        const matches = searchInIndex(searchTerm);
        let promptText = "לא נמצא קישור ישיר לפרק: '" + projectName + "'\n\n" + (matches.length === 0 ? "⚠️ לא מצאתי קבצים באינדקס.\n" : matches.map((m, i) => (i + 1) + ". " + m.name).join("\n")) + "\n👉 בחר מספר קובץ\n🔎 הקש 99 לחיפוש\n🛑 הקש 0 לביטול.";
        const response = ui.prompt("איתור בדרייב", promptText, ui.ButtonSet.OK_CANCEL);
        if (response.getSelectedButton() !== ui.Button.OK) return;
        let choice = parseInt(response.getResponseText()); if (choice === 0) return;
        if (choice === 99) { const searchRes = ui.prompt("חיפוש ממוקד", "הקלד מילה לחיפוש בדרייב:", ui.ButtonSet.OK); if (searchRes.getSelectedButton() === ui.Button.OK) searchTerm = searchRes.getResponseText().trim(); continue; } 
        if (choice >= 1 && choice <= matches.length) { originalDocId = matches[choice - 1].id; saveFileIdToMemory(projectName, originalDocId, ss); fileChosen = true; } else return ui.alert("בחירה לא תקינה.");
      }
    }

    ss.toast("מתחבר לדרייב...", "הכנה לסריקה", 3); let originalFile = DriveApp.getFileById(originalDocId);
    if (originalFile.getMimeType() === MimeType.MICROSOFT_WORD || originalFile.getMimeType() === "application/msword") {
      ss.toast("ממיר קובץ Word מאחורי הקלעים...", "המרה", 5);
      var res = autoConvertScanAndTrash(originalDocId, activeRow, projectName, categoryName);
      if(res.success) ui.alert("✅ סריקה הושלמה", res.message, ui.ButtonSet.OK); else ui.alert("❌ שגיאת סריקה", res.message, ui.ButtonSet.OK);
      return; 
    }
    executeScanCore(originalDocId, projectName, categoryName, activeRow, ss, ui);
  } catch (e) { ui.alert("❌ שגיאה: " + e.message); }
}

function autoConvertScanAndTrash(wordFileId, activeRow, projectName, categoryName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); let tempFileId = null;
  try {
    let originalFile = DriveApp.getFileById(wordFileId), parents = originalFile.getParents(), copyArgs = { title: "Temp_AutoScan_" + projectName };
    if (parents.hasNext()) copyArgs.parents = [{id: parents.next().getId()}];
    let tempFile = Drive.Files.copy(copyArgs, wordFileId, {convert: true}); tempFileId = tempFile.id;
    let doc = null, attempts = 0;
    while (attempts < 6) { try { doc = DocumentApp.openById(tempFileId); break; } catch(err) { attempts++; if (attempts >= 6) return { success: false, message: "ההמרה הצליחה אך פתיחת הקובץ נכשלה." }; Utilities.sleep(4000); } }
    
    const rawMissingItems = extractMissingTextSilent(doc, projectName); 
    if (rawMissingItems.length === 0) return { success: true, message: "לא נמצאו תגיות {{ }} בפרק." };
    const missingItems = removeDuplicates(rawMissingItems, projectName, ss);
    if (missingItems.length === 0) return { success: true, message: "נמצאו תגיות חוסרים, אך כולם כבר רשומים במערכת." };
    const processedItems = processItemsWithSmartDetectionSilent(categoryName, projectName, missingItems, ss);
    logToMissingSheet(projectName, categoryName, processedItems, ss);
    ss.getSheetByName(CONFIG.SHEET_NAME_MAIN).getRange(activeRow, CONFIG.COLS.MISSING_MARK).setValue(true); 
    return { success: true, message: "סריקה מושלמת: הוזנו " + processedItems.length + " חוסרים לטבלה." };
  } catch(e) { return { success: false, message: e.message }; } finally { if (tempFileId) { try { DriveApp.getFileById(tempFileId).setTrashed(true); } catch(err) {} } }
}

function executeScanCore(docIdToScan, projectName, categoryName, activeRow, ss, ui) {
  let doc = null; try { doc = DocumentApp.openById(docIdToScan); } catch(err) { return ui.alert("❌ שגיאה", "לא ניתן לפתוח מסמך", ui.ButtonSet.OK); }
  const rawMissingItems = extractMissingText(doc, projectName, ui); if (rawMissingItems.length === 0) return; 
  const missingItems = removeDuplicates(rawMissingItems, projectName, ss); if (missingItems.length === 0) return ui.alert("✅ סריקה הסתיימה", "נמצאו חוסרים בפרק, אך כולם בטבלה.", ui.ButtonSet.OK);
  ss.toast("מנתח דמויות ומשייך...", "עיבוד", 10);
  const processedItems = processItemsWithSmartDetection(categoryName, projectName, missingItems, ui, ss);
  logToMissingSheet(projectName, categoryName, processedItems, ss);
  ss.getSheetByName(CONFIG.SHEET_NAME_MAIN).getRange(activeRow, CONFIG.COLS.MISSING_MARK).setValue(true); 
  ui.alert("🎯 התהליך הושלם!", "הוזנו לטבלה: " + processedItems.length + " חוסרים חדשים.", ui.ButtonSet.OK);
}

function removeDuplicates(items, projectName, ss) {
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME_MISSING); if (!sheet) return items; 
  const data = sheet.getDataRange().getValues(), existingTexts = new Set(); for (let i = 1; i < data.length; i++) if (data[i][2] === projectName) existingTexts.add(data[i][5].toString().trim()); 
  return items.filter(item => { let cleanText = item.text.includes(":") ? item.text.substring(item.text.indexOf(":") + 1).trim() : item.text; return !existingTexts.has(cleanText); });
}

function extractMissingTextSilent(doc, projectName) { return extractMissingText(doc, projectName, null); }
function extractMissingText(doc, projectName, ui) {
  const paragraphs = doc.getBody().getParagraphs(), results = []; 
  let chapMatch = projectName.match(/פרק\s*([א-ת0-9]+)/i); if (!chapMatch) chapMatch = projectName.match(/([א-ת0-9]+)$/i);
  let targetChapter = chapMatch ? chapMatch[1].replace(/['"]/g, "") : null, targetNum = "", targetHeb = "";
  if (targetChapter) { if (isNaN(parseInt(targetChapter))) { targetHeb = targetChapter; targetNum = HEB_TO_NUM[targetChapter] ? HEB_TO_NUM[targetChapter].toString() : targetChapter; } else { targetNum = targetChapter; targetHeb = NUM_TO_HEB[parseInt(targetChapter)] || targetChapter; } }
  
  let hasChapterHeadings = false; 
  for (let i = 0; i < paragraphs.length; i++) if (paragraphs[i].getText().trim().match(/פרק\s*([א-ת0-9]+)/i) && paragraphs[i].getText().trim().length < 50 && !paragraphs[i].getText().trim().includes(":")) { hasChapterHeadings = true; break; }
  let inChapter = !hasChapterHeadings, enteredChapter = inChapter;
  
  for (let i = 0; i < paragraphs.length; i++) {
    let pText = paragraphs[i].getText().trim(); if (!pText) continue;
    let headingMatch = pText.match(/פרק\s*([א-ת0-9]+)/i), isHeading = headingMatch && pText.length < 50 && !pText.includes(":"), isDirectTitle = targetChapter && pText === targetChapter;
    if (isHeading || isDirectTitle) { if (targetChapter) { let foundChap = isHeading ? headingMatch[1].replace(/['"]/g, "") : pText; if (foundChap === targetNum || foundChap === targetHeb || foundChap === targetChapter) { inChapter = true; enteredChapter = true; } else if (inChapter && hasChapterHeadings) { inChapter = false; } } }
    
    if (inChapter) {
      let regex = /\{\{([\s\S]*?)\}\}/g; let match;
      while ((match = regex.exec(pText)) !== null) {
        let missingTxt = match[1].trim();
        if (missingTxt) {
          let contextText = ""; if (i > 0) contextText += paragraphs[i-1].getText() + "\n"; contextText += pText + "\n"; if (i < paragraphs.length - 1) contextText += paragraphs[i+1].getText(); 
          results.push({ text: missingTxt, context: contextText });
        }
      }
    }
  }
  if (ui && !enteredChapter) ui.alert("ℹ️ לא נמצא פרק", "המערכת חיפשה כותרת לפרק: '" + targetChapter + "' ולא מצאה.", ui.ButtonSet.OK);
  else if (ui && results.length === 0) ui.alert("ℹ️ פרק תקין", "הפרק נסרק, לא נמצאו בו תגיות {{ }}.", ui.ButtonSet.OK); 
  return results;
}

function processItemsWithSmartDetectionSilent(category, projectName, missingItems, ss) { return processCore(category, projectName, missingItems, null, ss); }
function processItemsWithSmartDetection(category, projectName, missingItems, ui, ss) { return processCore(category, projectName, missingItems, ui, ss); }
function processCore(category, projectName, missingItems, ui, ss) {
  let dbSheet = ss.getSheetByName(CONFIG.SHEET_NAME_ACTORS); if (!dbSheet) { dbSheet = ss.insertSheet(CONFIG.SHEET_NAME_ACTORS); dbSheet.appendRow(["קטגוריה", "פרויקט", "דמות", "שחקן מבצע", "קביעות", "קוד דמות"]); }
  
  let ruleType = "מרובה", catMainActor = ""; 
  if (category === "סיפור גדול" || category === "גיוונים") { ruleType = "קריין_בלבד"; catMainActor = (category === "גיוונים") ? "חנן" : "יוסלה אייזנבך"; } 
  else if (category === "סיפור בחוה") { ruleType = "שחקן_אחד_דמויות_משתנות"; catMainActor = "אביתר"; } 
  
  const processedItems = []; let localActorCache = {}; 
  for (let i = 0; i < missingItems.length; i++) {
    const item = missingItems[i]; let characterName = "", actorName = "", charCode = "";
    if (ruleType === "קריין_בלבד") { characterName = "קריין מספר"; actorName = catMainActor; } 
    else if (ruleType === "שחקן_אחד_דמויות_משתנות") {
      const charMatch = item.context.match(/([א-ת\s]+):\s*\{\{/);
      if (charMatch) characterName = charMatch[1].trim().replace(/[\*\_]/g, ''); else characterName = askGeminiForCharacter(item.context, item.text);
      if (!characterName) characterName = "לא זוהה אוטומטית"; actorName = catMainActor; 
    } 
    else { 
      const charMatch = item.context.match(/([א-ת\s]+):\s*\{\{/); 
      if (charMatch) characterName = charMatch[1].trim().replace(/[\*\_]/g, ''); else characterName = askGeminiForCharacter(item.context, item.text);
      if (ui && (!characterName || characterName === "לא ידוע" || characterName === "זיהוי נכשל")) characterName = ui.prompt("🤖 זיהוי ידני", "לא זיהיתי דמות במשפט:\n\"" + item.text + "\"\nמי הדובר?", ui.ButtonSet.OK).getResponseText().trim() || "לא זוהה";
      else if (!characterName) characterName = "לא זוהה אוטומטית";
      
      const codeSplitMatch = characterName.match(/^(\d+)\s*[-–—]\s*(.+)$/); if (codeSplitMatch) { charCode = codeSplitMatch[1].trim(); characterName = codeSplitMatch[2].trim(); }
      if (localActorCache[characterName]) actorName = localActorCache[characterName]; 
      else {
        actorName = getActorFromDB(category, characterName, charCode, dbSheet);
        if (!actorName || actorName === "טרם שובץ") { 
          let promptNameDisplay = charCode ? (charCode + " - " + characterName) : characterName; 
          if (ui) { actorName = ui.prompt("🧠 דמות חדשה: " + promptNameDisplay, "הזן שם שחקן:", ui.ButtonSet.OK).getResponseText().trim(); if (actorName !== "") dbSheet.appendRow([category, projectName, characterName, actorName, "קבוע", charCode]); else actorName = "טרם שובץ"; } else { actorName = "טרם שובץ"; dbSheet.appendRow([category, projectName, characterName, actorName, "דורש שיבוץ ידני", charCode]); } 
        }
        localActorCache[characterName] = actorName;
      }
    }
    let combinedCharacterRole = charCode ? (charCode + " - " + characterName) : characterName, cleanTextForTable = item.text.includes(":") ? item.text.substring(item.text.indexOf(":") + 1).trim() : item.text; 
    processedItems.push({ text: cleanTextForTable, combinedChar: combinedCharacterRole, actor: actorName });
  } return processedItems;
}

function askGeminiForCharacter(context, missingText) { const payload = { "contents": [{ "parts": [{ "text": "אתה מנתח תסריטים.\nמתוך הטקסט (הכולל הקשר):\n" + context + "\nמי הדמות שמדברת את הטקסט '" + missingText + "'? השב רק את שם הדמות ללא נקודתיים." }] }] }; try { const json = JSON.parse(UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key=" + CONFIG.GEMINI_API_KEY, { "method": "post", "contentType": "application/json", "payload": JSON.stringify(payload), "muteHttpExceptions": true }).getContentText()); if (json.candidates && json.candidates[0]) return json.candidates[0].content.parts[0].text.trim().replace(/['":*{}\[\]]/g, "") || "לא ידוע"; } catch (e) { } return null; }
function getActorFromDB(category, characterName, charCode, dbSheet) { const data = dbSheet.getDataRange().getValues(); for (let i = 1; i < data.length; i++) { if (data[i][0] === category) { let dbChar = data[i][2] ? data[i][2].toString().trim() : "", dbActor = data[i][3], dbCode = data[i][5] ? data[i][5].toString().trim() : ""; if (dbActor === "טרם שובץ") continue; if (charCode && dbCode && charCode === dbCode) return dbActor; if (dbChar && (characterName.includes(dbChar) || dbChar.includes(characterName))) return dbActor; } } return null; }
function getVerifiedCategory(rawCategory, ui, ss) { if (!rawCategory) return null; let cleanCat = rawCategory.toString().trim(); if (CONFIG.VALID_CATEGORIES.includes(cleanCat)) return cleanCat; let transSheet = ss.getSheetByName("תרגום_קטגוריות"); if (transSheet) { let data = transSheet.getDataRange().getValues(); for (let i = 1; i < data.length; i++) if (data[i][0].toString().trim() === cleanCat) return data[i][1]; } if (!ui) return cleanCat; let pt = "קטגוריה לא מוכרת: '" + cleanCat + "'\n"; CONFIG.VALID_CATEGORIES.forEach((c, i) => pt += (i + 1) + ". " + c + "\n"); const res = ui.prompt("⚠️ קטגוריה", pt, ui.ButtonSet.OK_CANCEL); if (res.getSelectedButton() !== ui.Button.OK) return null; let choice = parseInt(res.getResponseText()); if (isNaN(choice) || choice < 1 || choice > CONFIG.VALID_CATEGORIES.length) return null; let chosenCategory = CONFIG.VALID_CATEGORIES[choice - 1]; if (!transSheet) { transSheet = ss.insertSheet("תרגום_קטגוריות"); transSheet.appendRow(["ערך בטבלה", "קטגוריית אם"]); } transSheet.appendRow([cleanCat, chosenCategory]); return chosenCategory; }
function getFileIdFromMemory(projectName, ss) { let sheet = ss.getSheetByName(CONFIG.SHEET_NAME_MEMORY); if (!sheet) return null; let data = sheet.getDataRange().getValues(); for (let i = 1; i < data.length; i++) if (data[i][0] === projectName) return data[i][1]; return null; }
function saveFileIdToMemory(projectName, fileId, ss) { let sheet = ss.getSheetByName(CONFIG.SHEET_NAME_MEMORY); if (!sheet) { sheet = ss.insertSheet(CONFIG.SHEET_NAME_MEMORY); sheet.appendRow(["שם פרויקט", "מזהה קובץ"]); } sheet.appendRow([projectName, fileId]); }
function logToMissingSheet(projectName, category, processedItems, ss) { let missingSheet = ss.getSheetByName(CONFIG.SHEET_NAME_MISSING); if (!missingSheet) { missingSheet = ss.insertSheet(CONFIG.SHEET_NAME_MISSING); missingSheet.appendRow(["תאריך", "קטגוריה", "פרויקט", "דמות/תפקיד", "שחקן מבצע", "טקסט חסר", "סטטוס"]); } const fd = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm"); processedItems.forEach(item => missingSheet.appendRow([fd, category, projectName, item.combinedChar, item.actor, item.text, "חסר"])); }
// ==========================================================================
// פונקציית ייבוא תסריט ייעודית מתוך ממשק הניהול של חדר ההקלטות
// ==========================================================================
function importScriptToRecordings(projectName, categoryName, scriptText) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("מעקב הקלטות");
    if (!sheet) {
        sheet = ss.insertSheet("מעקב הקלטות");
        sheet.appendRow(["קטגוריה", "פרויקט", "פרק (רלוונטי לצוות שבע)", "שם דמות", "שחקן מבצע", "קוד דמות", "סטטוס הקלטה", "סה\"כ פסקאות"]);
    }

    var ruleType = "matrix";
    if (categoryName === "סיפור גדול" || categoryName === "גיוונים" || categoryName === "סיפור בחוה") ruleType = "single";
    else if (categoryName === "משפחת חכמי") ruleType = "chars_only";

    // אם זה פרויקט של שורה אחת שלא דורש ניתוח, רושמים ישר ויוצאים
    if (ruleType === "single") {
        var defaultActor = (categoryName === "סיפור גדול") ? "יוסלה אייזנבך" : (categoryName === "גיוונים" ? "חנן" : "אביתר");
        sheet.appendRow([categoryName, projectName, "כללי", "קריין/דמויות", defaultActor, "", "ממתין", 1]);
        return { success: true, message: "הפרויקט הוגדר בהצלחה (ללא צורך בניתוח AI)." };
    }

    // אחרת: הפעלת ג'ימיני לפי סוג הפרויקט
    var prompt = "";
    if (ruleType === "chars_only") {
        prompt = "זהו תסריט. חלץ ממנו את כל הדמויות המדברות. החזר JSON Array טהור (ללא טקסט נוסף וללא פורמט Markdown) במבנה: [{\"charName\": \"שם הדמות\"}]\nהטקסט:\n" + scriptText;
    } else {
        prompt = "זהו תסריט. חלץ ממנו את הדמויות ואת כמות הפסקאות שכל דמות מדברת בכל פרק (ספור רק רפליקות של דמויות, התעלם מהוראות בימוי וקריינות). החזר JSON Array טהור במבנה:\n[{\"chapter\": \"שם הפרק\", \"characters\": [{\"charName\": \"שם הדמות\", \"paragraphs\": מספר_פסקאות}]}]\nהטקסט:\n" + scriptText;
    }

    var payload = { "contents": [{ "parts": [{ "text": prompt }] }] };
    var response = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key=" + CONFIG.GEMINI_API_KEY, {
      "method": "post", "contentType": "application/json", "payload": JSON.stringify(payload), "muteHttpExceptions": true
    });
    
    var json = JSON.parse(response.getContentText());
    var resultText = json.candidates[0].content.parts[0].text.replace(/```json/g, "").replace(/```/g, "").trim();
    var parsedData = JSON.parse(resultText);

    var dbActors = ss.getSheetByName("מאגר שחקנים");

    // אכלוס האקסל לפי המבנה שחזר
    if (ruleType === "chars_only") {
        parsedData.forEach(function(c) {
            var actor = getActorFromDB(categoryName, c.charName, "", dbActors) || "טרם שובץ";
            sheet.appendRow([categoryName, projectName, "כללי", c.charName, actor, "", "ממתין", 1]);
        });
    } else {
        parsedData.forEach(function(chap) {
            chap.characters.forEach(function(c) {
                var codeMatch = c.charName.match(/^(\d+)\s*[-–—]\s*(.+)$/);
                var charCode = "", cleanCharName = c.charName;
                if (codeMatch) { charCode = codeMatch[1].trim(); cleanCharName = codeMatch[2].trim(); }
                var actor = getActorFromDB(categoryName, cleanCharName, charCode, dbActors) || "טרם שובץ";
                sheet.appendRow([categoryName, projectName, chap.chapter, cleanCharName, actor, charCode, "ממתין", c.paragraphs]);
            });
        });
    }
    return { success: true, message: "התסריט נותח בהצלחה והתווסף לחדר ההקלטות!" };
  } catch(e) { 
    return { success: false, message: "שגיאה בניתוח: " + e.message }; 
  }
}
// ==========================================================================
// פונקציית ייבוא תסריט ייעודית מתוך ממשק הניהול של חדר ההקלטות
// ==========================================================================
function importScriptToRecordings(projectName, categoryName, scriptText) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("מעקב הקלטות");
    if (!sheet) {
        sheet = ss.insertSheet("מעקב הקלטות");
        sheet.appendRow(["קטגוריה", "פרויקט", "פרק (רלוונטי לצוות שבע)", "שם דמות", "שחקן מבצע", "קוד דמות", "סטטוס הקלטה", "סה\"כ פסקאות"]);
    }

    var ruleType = "matrix";
    if (categoryName === "סיפור גדול" || categoryName === "גיוונים" || categoryName === "סיפור בחוה") ruleType = "single";
    else if (categoryName === "משפחת חכמי") ruleType = "chars_only";

    // אם זה פרויקט של שורה אחת שלא דורש ניתוח, רושמים ישר ויוצאים
    if (ruleType === "single") {
        var defaultActor = (categoryName === "סיפור גדול") ? "יוסלה אייזנבך" : (categoryName === "גיוונים" ? "חנן" : "אביתר");
        sheet.appendRow([categoryName, projectName, "כללי", "קריין/דמויות", defaultActor, "", "ממתין", 1]);
        return { success: true, message: "הפרויקט הוגדר בהצלחה (ללא צורך בניתוח AI)." };
    }

    // אחרת: הפעלת ג'ימיני לפי סוג הפרויקט
    var prompt = "";
    if (ruleType === "chars_only") {
        prompt = "זהו תסריט. חלץ ממנו את כל הדמויות המדברות. החזר JSON Array טהור (ללא טקסט נוסף וללא פורמט Markdown) במבנה: [{\"charName\": \"שם הדמות\"}]\nהטקסט:\n" + scriptText;
    } else {
        prompt = "זהו תסריט. חלץ ממנו את הדמויות ואת כמות הפסקאות שכל דמות מדברת בכל פרק (ספור רק רפליקות של דמויות, התעלם מהוראות בימוי וקריינות). החזר JSON Array טהור במבנה:\n[{\"chapter\": \"שם הפרק\", \"characters\": [{\"charName\": \"שם הדמות\", \"paragraphs\": מספר_פסקאות}]}]\nהטקסט:\n" + scriptText;
    }

    var payload = { "contents": [{ "parts": [{ "text": prompt }] }] };
    var response = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1beta/models/gemini-pro:generateContent?key=" + CONFIG.GEMINI_API_KEY, {
      "method": "post", "contentType": "application/json", "payload": JSON.stringify(payload), "muteHttpExceptions": true
    });
    
    var json = JSON.parse(response.getContentText());
    
    // -- הגנה מקריסות: בדיקה האם ג'ימיני באמת החזיר תוצאה --
    if (!json.candidates || !json.candidates[0] || !json.candidates[0].content) {
       var errorMsg = json.error ? json.error.message : "ה-AI לא החזיר נתונים.";
       return { success: false, message: "שגיאת AI: " + errorMsg };
    }

    var resultText = json.candidates[0].content.parts[0].text.replace(/```json/g, "").replace(/```/g, "").trim();
    var parsedData = JSON.parse(resultText);

    var dbActors = ss.getSheetByName("מאגר שחקנים");

    // אכלוס האקסל לפי המבנה שחזר
    if (ruleType === "chars_only") {
        parsedData.forEach(function(c) {
            var actor = getActorFromDB(categoryName, c.charName, "", dbActors) || "טרם שובץ";
            sheet.appendRow([categoryName, projectName, "כללי", c.charName, actor, "", "ממתין", 1]);
        });
    } else {
        parsedData.forEach(function(chap) {
            chap.characters.forEach(function(c) {
                var codeMatch = c.charName.match(/^(\d+)\s*[-–—]\s*(.+)$/);
                var charCode = "", cleanCharName = c.charName;
                if (codeMatch) { charCode = codeMatch[1].trim(); cleanCharName = codeMatch[2].trim(); }
                var actor = getActorFromDB(categoryName, cleanCharName, charCode, dbActors) || "טרם שובץ";
                sheet.appendRow([categoryName, projectName, chap.chapter, cleanCharName, actor, charCode, "ממתין", c.paragraphs]);
            });
        });
    }
    return { success: true, message: "התסריט נותח בהצלחה והתווסף לחדר ההקלטות!" };
  } catch(e) { 
    return { success: false, message: "שגיאה בניתוח: " + e.message }; 
  }
}