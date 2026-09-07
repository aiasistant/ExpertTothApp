// ==========================================
// LAPSZABÁSZ TERMINÁL BACKEND (Önálló modul)
// ==========================================

function getLiveSzabaszatData() {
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

    let erpStatus = String(row[1] || "").trim(); // B oszlop: ERP Státusz
    let currentPhase = String(row[2] || "");     // C oszlop: Jelenlegi Fázis
    
    let workflow = String(row[10] || "").replace(/\s/g, '').replace(/\./g, ','); // K oszlop
    let completed = String(row[11] || "").replace(/\s/g, '').replace(/\./g, ','); // L oszlop
    
    // Csak azokat vizsgáljuk, amikben van "1" (Szabászat)
    if (!workflow.split(",").includes("1")) continue;
    
    let remainingWorkflow = workflow;
    if (completed && remainingWorkflow.startsWith(completed)) {
      remainingWorkflow = remainingWorkflow.substring(completed.length).replace(/^,/, '');
    }
    
    if (!remainingWorkflow.split(",").includes("1")) continue;

    let isNext = remainingWorkflow.startsWith("1");
    let isKikulidve = (erpStatus === "Szabászatra küldve");
    
    let isActive = (isNext && isKikulidve);
    if (currentPhase === "Szabászat folyamatban") isActive = true;
    
    let jobStatus = (currentPhase === "Szabászat folyamatban") ? "Folyamatban" : "Várakozó";
    
    const fullId = String(row[6] || "").trim(); // G oszlop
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
      rowNumber: i + 1, 
      id: fullId, 
      vevo: String(row[7] || ""), 
      link: projectLink,
      workflow: workflow, 
      completed: completed, 
      szin: String(row[13] || ""), 
      m2: parseFloat(row[14]) || 0, // O oszlop: Szabás m2
      tarolo: String(row[12] || ""), // M oszlop: Tároló
      isActive: isActive, 
      prioCode: prioCode, 
      status: jobStatus
    });
  }
  return jobs;
}

function startSzabaszatJobInSheet(rowNumber) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Adatbázis_MASTER");
  sheet.getRange(rowNumber, 3).setValue("Szabászat folyamatban");
  
  const pId = sheet.getRange(rowNumber, 7).getValue();
  const szin = sheet.getRange(rowNumber, 14).getValue();
  if (typeof logEvent === "function") logEvent(pId, "Szabászat elindítva", "Tétel: " + szin);
  return true;
}

function finishSzabaszatJob(rowNumber, taroloVal) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Adatbázis_MASTER");
  
  const kArr = String(sheet.getRange(rowNumber, 11).getValue()).replace(/\s/g, '').replace(/\./g, ',').split(",");
  const index1 = kArr.indexOf("1");
  let kovetkezoFazis = "Gyártás befejezve";
  
  if (index1 !== -1) {
    sheet.getRange(rowNumber, 12).setValue(kArr.slice(0, index1 + 1).join(",")); 
    if (index1 + 1 < kArr.length) {
      const nevek = {"2": "Élzárásra vár", "3": "CNC-re vár", "4": "Összekészítésre vár"};
      kovetkezoFazis = nevek[kArr[index1 + 1]] || (kArr[index1 + 1] + ". folyamatra vár");
    }
  }
  
  sheet.getRange(rowNumber, 3).setValue(kovetkezoFazis); 
  sheet.getRange(rowNumber, 16).setValue("Kész"); 
  
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy.MM.dd HH:mm");
  sheet.getRange(rowNumber, 17).setValue(timestamp); 
  
  if (taroloVal && taroloVal.trim() !== "") {
    sheet.getRange(rowNumber, 13).setValue(taroloVal);
  }
  
  const pId = sheet.getRange(rowNumber, 7).getValue();
  const szin = sheet.getRange(rowNumber, 14).getValue();
  if (typeof logEvent === "function") logEvent(pId, "Szabászat befejezve", "Tétel: " + szin + " -> Helye: " + taroloVal + " -> Új státusz: " + kovetkezoFazis);
  return true;
}