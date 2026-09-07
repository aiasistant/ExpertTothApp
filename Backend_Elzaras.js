function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Elzaras')
    .setTitle('EXPERT - Élzárási Terminál')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function setupERPV3_SmartFilter() {
  const oldFileId = "1CPxhYnS2XgaEo4PoyWZLHl0_Na_v-oBltXub8wPenXw";
  const oldSs = SpreadsheetApp.openById(oldFileId);
  const oldSheet = oldSs.getSheetByName("Rendelések");
  const oldLastCol = oldSheet.getLastColumn();
  const rawHeaders = oldSheet.getRange(1, 1, 1, oldLastCol).getValues()[0];
  const tisztitottFejlecek = [];
  rawHeaders.forEach((header) => {
    let kizar = false;
    const l = String(header).toLowerCase().trim();
    if (!l) kizar = true;
    if (l === "x" || l === "szabható" || l === "kész") kizar = true;
    const tiltottSzavak = ["státusz", "folyamatban", "állapot", "rögzítés", "befejezve"];
    tiltottSzavak.forEach(szo => { if (l.includes(szo)) kizar = true; });
    if (!kizar) tisztitottFejlecek.push(header);
  });
  const erpHeaders = ["ERP: Projekt ID", "ERP: Státusz", "ERP: Jelenlegi Fázis", "ERP: Hiánycikk", "ERP: Állomásra érkezett", "ERP: Állásidő (óra)"];
  const finalHeaders = [...erpHeaders, ...tisztitottFejlecek];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = "Adatbázis_MASTER";
  let newSheet = ss.getSheetByName(sheetName);
  if (!newSheet) {
    newSheet = ss.insertSheet(sheetName);
  } else {
    newSheet.clear();
  }
  newSheet.getRange(1, 1, 1, finalHeaders.length).setValues([finalHeaders]);
  const erpRange = newSheet.getRange(1, 1, 1, erpHeaders.length);
  erpRange.setBackground("#1a73e8").setFontColor("white").setFontWeight("bold");
  if (tisztitottFejlecek.length > 0) {
    const originalRange = newSheet.getRange(1, erpHeaders.length + 1, 1, tisztitottFejlecek.length);
    originalRange.setBackground("#5f6368").setFontColor("white").setFontWeight("bold");
  }
  newSheet.setFrozenRows(1);
  newSheet.setFrozenColumns(3);
  const formulaRange = newSheet.getRange("F2:F500");
  formulaRange.setFormula('=IF(AND(A2<>""; E2<>""); ROUND((NOW()-E2)*24; 1); "")');
  SpreadsheetApp.getUi().alert("Generálás Kész!");
}

function formatHeadersMaster() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Adatbázis_MASTER");
  if (!sheet) return;
  const lastCol = sheet.getLastColumn();
  sheet.getRange(1, 1, 1, lastCol).setFontFamily("Roboto").setFontSize(10).setVerticalAlignment("middle");
  sheet.getRange(1, 1, 1, 6).setBackground("#1a73e8").setFontColor("white").setFontWeight("bold");
  sheet.getRange(1, 7, 1, 3).setBackground("#e8eaed").setFontColor("#3c4043").setFontWeight("bold");
  sheet.getRange(1, 10, 1, 5).setBackground("#e6f4ea").setFontColor("#137333").setFontWeight("bold");
  sheet.getRange(1, 15, 1, 5).setBackground("#fef7e0").setFontColor("#b06000").setFontWeight("bold");
  sheet.getRange(1, 20, 1, lastCol - 19).setBackground("#f3e5f5").setFontColor("#7b1fa2").setFontWeight("bold");
  sheet.getRange(1, 1, 1, lastCol).setBorder(null, null, null, true, true, null, "white", SpreadsheetApp.BorderStyle.SOLID);
}

function getLiveElzarasData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Adatbázis_MASTER");
  if (!sheet) throw new Error("Nem található az 'Adatbázis_MASTER' munkalap!");
  
  const data = sheet.getDataRange().getValues();
  const parentFolderId = "1cKobQBpMmVaD_0KStrSyQ8h0Dt8xLewF";
  const folderMap = {};
  try {
    const parentFolder = DriveApp.getFolderById(parentFolderId);
    const subFolders = parentFolder.getFolders();
    while (subFolders.hasNext()) {
      const folder = subFolders.next();
      const folderName = folder.getName();
      if (folderName && folderName.length >= 4) {
        folderMap[folderName.substring(0, 4)] = folder.getUrl();
      }
    }
  } catch (e) { console.error("Drive hiba: " + e.message); }
  
  const jobs = [];
  const today = new Date();
  
  for (let i = 2; i < data.length; i++) {
    const row = data[i];
    if (!row[0] || String(row[1]).trim() === "Kész") continue;
    
    let workflow = String(row[10] || "").replace(/\s/g, '').replace(/\./g, ',');
    let completed = String(row[11] || "").replace(/\s/g, '').replace(/\./g, ',');
    if (!workflow.split(",").includes("2")) continue;
    
    let remainingWorkflow = workflow;
    if (completed && remainingWorkflow.startsWith(completed)) {
      remainingWorkflow = remainingWorkflow.substring(completed.length).replace(/^,/, '');
    }
    if (!remainingWorkflow.split(",").includes("2")) continue;
    
    let currentPhase = String(row[2] || "");
    let jobStatus = (currentPhase === "Élzárás folyamatban") ? "Folyamatban" : "Várakozó";
    
    const fullId = String(row[6] || "").trim();
    if (!fullId) continue; 
    const projectLink = folderMap[fullId.substring(0, 4)] || "#";
    
    let prioCode = 4;
    const beerkezes = row[8] instanceof Date ? row[8] : null;
    if (currentPhase.toUpperCase().includes("SÜRGŐS")) {
      prioCode = 1;
    } else if (beerkezes && !isNaN(beerkezes.getTime())) {
      const diffDays = Math.ceil(Math.abs(today - beerkezes) / (1000 * 60 * 60 * 24));
      if (diffDays > 9) prioCode = 2;
      else if (diffDays >= 7) prioCode = 3;
    }
    
    jobs.push({
      rowNumber: i + 1, id: fullId, vevo: String(row[7] || ""), link: projectLink,
      workflow: workflow, completed: completed, szin: String(row[13] || ""),
      elzaro: String(row[17] || ""), hossz: parseFloat(row[18]) || 0,
      tarolo: String(row[19] || ""), prioCode: prioCode, status: jobStatus
    });
  }
  return jobs;
}

function startElzarasJobInSheet(rowNumber) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Adatbázis_MASTER");
  sheet.getRange(rowNumber, 3).setValue("Élzárás folyamatban");
  
  const pId = sheet.getRange(rowNumber, 7).getValue();       
  const szin = sheet.getRange(rowNumber, 14).getValue();     
  const elzaro = sheet.getRange(rowNumber, 18).getValue();   
  const hossz = sheet.getRange(rowNumber, 19).getValue();    
  const tetelInfo = szin + " | " + elzaro + " (" + hossz + " m)";
  
  logEvent(pId, "Élzárás elindítva", "Tétel: " + tetelInfo);
  return true;
}

function finishElzarasJob(rowNumber) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Adatbázis_MASTER");
  
  const kArr = String(sheet.getRange(rowNumber, 11).getValue()).replace(/\s/g, '').replace(/\./g, ',').split(",");
  const index2 = kArr.indexOf("2");
  
  let kovetkezoFazis = "Gyártás befejezve";
  if (index2 !== -1) {
    sheet.getRange(rowNumber, 12).setValue(kArr.slice(0, index2 + 1).join(","));
    if (index2 + 1 < kArr.length) {
      const nevek = {"1": "Szabásra vár", "3": "CNC-re vár", "4": "Összekészítésre vár"};
      kovetkezoFazis = nevek[kArr[index2 + 1]] || (kArr[index2 + 1] + ". folyamatra vár");
    }
  }
  sheet.getRange(rowNumber, 3).setValue(kovetkezoFazis);
  
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy.MM.dd HH:mm");
  sheet.getRange(rowNumber, 21).setValue(timestamp);
  
  const pId = sheet.getRange(rowNumber, 7).getValue();
  const szin = sheet.getRange(rowNumber, 14).getValue();
  const elzaro = sheet.getRange(rowNumber, 18).getValue();
  const hossz = sheet.getRange(rowNumber, 19).getValue();
  const tetelInfo = szin + " | " + elzaro + " (" + hossz + " m)";
  
  logEvent(pId, "Élzárás befejezve", "Tétel: " + tetelInfo + " -> Új státusz: " + kovetkezoFazis);
  return true;
}

function logEvent(projectId, muvelet, reszletek) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let logSheet = ss.getSheetByName("Rendszernapló_Log");
  if (!logSheet) {
    logSheet = ss.insertSheet("Rendszernapló_Log");
    logSheet.appendRow(["Időbélyeg", "Projekt ID", "Munkaállomás", "Esemény", "Felhasználó", "Megjegyzés"]);
    logSheet.getRange("A1:F1").setFontWeight("bold").setBackground("#e06666").setFontColor("white");
  }
  const idopont = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy.MM.dd HH:mm:ss");
  logSheet.appendRow([idopont, projectId, "Élzárási Terminál", muvelet, "Kezelő", reszletek]);
}