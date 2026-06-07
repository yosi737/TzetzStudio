/**
* מחזירה את שם החודש העברי עבור תאריך או טווח תאריכים.
* @param {input} input תאריך בודד או טווח של תאריכים (למשל D3:D).
* @return שם החודש העברי.
* @customfunction
*/
function HEBREW_MONTH(input) {
 if (Array.isArray(input)) {
   return input.map(function(row) {
     return row.map(function(cell) {
       if (!cell || cell === "" || isNaN(new Date(cell).getTime())) return "";
       try {
         var date = new Date(cell);
         var formatter = new Intl.DateTimeFormat('he-IL-u-ca-hebrew', {month: 'long'});
         return formatter.format(date);
       } catch(e) { return "שגיאה"; }
     });
   });
 } else {
   if (!input || input === "" || isNaN(new Date(input).getTime())) return "";
   var date = new Date(input);
   var formatter = new Intl.DateTimeFormat('he-IL-u-ca-hebrew', {month: 'long'});
   return formatter.format(date);
 }
}
