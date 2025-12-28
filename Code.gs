function doGet() {
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('منصة التربية المتميزة الذكية')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// جلب نتيجة الطالب
function getStudentResult(code, level) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets(); 
  const searchCode = code.toString().trim();
  const searchLevel = level.toString().trim();
  
  for (let s = 0; s < sheets.length; s++) {
    let sheet = sheets[s];
    if (["المشرفين", "الإعدادات"].includes(sheet.getName())) continue;
    let data = sheet.getDataRange().getValues();
    let headers = data[0];
    
    for (let i = 1; i < data.length; i++) {
      let rowCode = data[i][1].toString().trim();
      let rowLevel = data[i][2].toString().trim();
      if (rowCode === searchCode && rowLevel === searchLevel) {
        let res = { info: { name: data[i][0], level: data[i][2], class: sheet.getName() }, scores: [], total: 0, count: 0 };
        for (let j = 4; j < 8; j++) {
           res.scores.push({ subject: headers[j], score: data[i][j] });
           res.total += (parseFloat(data[i][j]) || 0); res.count++;
        }
        res.percentage = res.count > 0 ? ((res.total / (res.count * 100)) * 100).toFixed(1) : 0;
        return res;
      }
    }
  }
  return null;
}

// جلب بيانات لوحة الإشراف
function getAdminDashboard(adminCode) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const adminSheet = ss.getSheetByName("المشرفين");
  if (!adminSheet) return { success: false };
  const admins = adminSheet.getDataRange().getValues();
  let user = null;
  for (let i = 1; i < admins.length; i++) {
    if (admins[i][1].toString().trim() === adminCode.toString().trim()) {
      user = { name: admins[i][0], role: admins[i][2], allowedLevel: admins[i][3] };
      break;
    }
  }
  if (!user) return { success: false };

  let allData = [];
  ss.getSheets().forEach(sheet => {
    if (["المشرفين", "الإعدادات"].includes(sheet.getName())) return;
    let data = sheet.getDataRange().getValues();
    data.slice(1).forEach(row => {
      if (!row[0]) return;
      if (user.role === "مدير" && row[2] !== user.allowedLevel) return;
      let sum = 0, cnt = 0;
      for (let j = 4; j < 8; j++) { sum += (parseFloat(row[j]) || 0); cnt++; }
      allData.push({ 
        name: row[0], level: row[2], grade: row[3], class: sheet.getName(), 
        avg: cnt > 0 ? (sum / cnt) : 0, phone: row[8] || "" 
      });
    });
  });
  return { success: true, user: user, data: allData };
}