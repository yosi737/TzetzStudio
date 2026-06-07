// ==========================================================================
// 1. הגדרות מערכת, משתנים גלובליים ופונקציות עזר (Config & Helpers)
// ==========================================================================

const SPREADSHEET_ID = '1vxgF9mBKMU4eMjDs207fI5fSOq_zDUPxD1CDhg-n2D0'; 

const CONFIG = {
  GEMINI_API_KEY: "AIzaSyARH0yUFBwIZwErZOeRn878vSJgm9YysFA",
  ROOT_FOLDER_IDS: [
    "1NevE6SsAtrAn4IEiku2tsRFVXQBontin", // התיקייה הראשית
    "1VjDDadkCCX3wWta6snVPZvb5l8JtOk4V"  // תיקיית ערכות רבעוניות
  ],
  SHEET_NAME_MAIN: "סטטוס הפקה",
  SHEET_NAME_ACTORS: "מאגר שחקנים",
  SHEET_NAME_MEMORY: "זכרון_קבצים",
  SHEET_NAME_INDEX: "אינדקס_דרייב",
  SHEET_NAME_MISSING: "טבלת חוסרים",
  
  COLS: { CATEGORY: 1, PROJECT: 2, SEND_DATE: 4, RECORDING: 15, DEADLINE: 16, MISSING_MARK: 21, CANCELLED: 38, LINK: 40 },
  VALID_CATEGORIES: ["צוות שבע", "גיוונים", "סיפור גדול", "משפחת חכמי", "סיפור בחוה", "ערכה רבעונית"]
};

const STAGE_COLS = [
  { num: 1,  name: 'כתיבה - ש.מנדל', done: 6, deadline: 7, actual: 8 },
  { num: 2,  name: 'הגהת טקסט - ח.רוז', done: 9, deadline: 10, actual: 11 },
  { num: 3,  name: 'הכנה להפקה - ל. שפיגלר', done: 12, deadline: 13, actual: 14 },
  { num: 4,  name: 'תיאום שחקנים והקלטה - י. יוטקובסקי', done: 15, deadline: 16, actual: 17 },
  { num: 5,  name: 'הושבות - ל. שפיגלר', done: 18, deadline: 19, actual: 20 },
  { num: 6,  name: 'עריכת אודיו ומיקס - י. שפיגלר', done: 22, deadline: 23, actual: 24 },
  { num: 7,  name: 'הגהת אודיו - ח. רוז', done: 25, deadline: 26, actual: 27 },
  { num: 8,  name: 'תיקונים - י. שפיגלר', done: 28, deadline: 29, actual: 30 },
  { num: 9,  name: 'אישור סופי - ח. רוז', done: 31, deadline: 32, actual: 33 },
  { num: 10, name: 'העלאה לבוט - ח. קנפלמכר', done: 34, deadline: 35, actual: 36 }
];

const globalEmailMap = {
  "ש. מנדל": "ca6150805@gmail.com", "ח. רוז": "ch6150805@gmail.com",
  "ל. שפיגלר": "7116785@gmail.com", "י. יוטקובסקי": "yotav7@gmail.com",
  "י. שפיגלר": "yosiglr2@gmail.com", "ח. קנפלמכר": "avt6150805@gmail.com"
};

const HEB_TO_NUM = {'א':1,'ב':2,'ג':3,'ד':4,'ה':5,'ו':6,'ז':7,'ח':8,'ט':9,'י':10,'יא':11,'יב':12,'יג':13,'יד':14,'טו':15,'טז':16,'יז':17,'יח':18,'יט':19,'כ':20};
const NUM_TO_HEB = {1:'א',2:'ב',3:'ג',4:'ד',5:'ה',6:'ו',7:'ז',8:'ח',9:'ט',10:'י',11:'יא',12:'יב',13:'יג',14:'יד',15:'טו',16:'טז',17:'יז',18:'יח',19:'יט',20:'כ'};

// פונקציות עזר גלובליות
function formatDate(val) {
  if (!val || val === '' || val === false || val === 'FALSE' || val === 0 || val === '0') return '';
  try {
    var d = new Date(val); if (isNaN(d.getTime())) return String(val);
    var year = d.getFullYear(); if (year === 1970 || year === 1899 || year === 1969) return ''; 
    return d.getDate().toString().padStart(2, '0') + '/' + (d.getMonth() + 1).toString().padStart(2, '0') + '/' + year;
  } catch(e) { return String(val); }
}

function calcUrgency(deadline, currentStage) {
  if (currentStage >= 11) return 'done'; if (!deadline || deadline === '') return 'ok';
  try {
    var d = new Date(deadline); if (isNaN(d.getTime()) || d.getFullYear() === 1970 || d.getFullYear() === 1899) return 'ok';
    var diff = (d - new Date()) / (1000 * 60 * 60 * 24); 
    if (diff < 0 || diff < 7) return 'urgent'; if (diff < 21) return 'warning'; return 'ok';
  } catch(e) { return 'ok'; }
}

function esc(str) { 
  return String(str||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#039;'); 
}
// =========================================================
// 🛠️ מנוע אבחון ושאיבת נתונים חסין קריסות (להדביק בתחתית הקובץ)
// =========================================================

