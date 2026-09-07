// ==========================================
// 1. FŐ MENÜ ÉS ABLAKOK MEGNYITÁSA
// ==========================================
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Expert-Tóth Terminálok')
    .addItem('Munkafelvétel megnyitása', 'munkafelvetelMegnyitasa')
    .addItem('Lapszabász Terminál megnyitása', 'megnyitSzabaszatTerminal') // <-- ÚJ MENÜPONT
    .addItem('Élzáróterminál megnyitása', 'elzarasTerminalMegnyitasa')
    .addToUi();
}

function munkafelvetelMegnyitasa() {
  var html = HtmlService.createTemplateFromFile('munkafelvetel').evaluate()
    .setWidth(1050).setHeight(850).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  SpreadsheetApp.getUi().showModalDialog(html, 'Expert-Tóth Munkafelvétel');
}

function megnyitSzabaszatModul(customerName, orderId) {
  var t = HtmlService.createTemplateFromFile('szabaszat_modul');
  t.customerName = customerName || "";
  t.orderId = orderId || "";
  
  var html = t.evaluate().setWidth(1250).setHeight(700);
  SpreadsheetApp.getUi().showModalDialog(html, 'Tételes Szabásjegyzék');
}

// <-- ÚJ INDÍTÓ FÜGGVÉNY A MŰHELYNEK SZÁNT LAPSZABÁSZ TERMINÁLHOZ
function megnyitSzabaszatTerminal() {
  var html = HtmlService.createHtmlOutputFromFile('Szabaszat_Terminal')
    .setWidth(1550)
    .setHeight(850);
  SpreadsheetApp.getUi().showModalDialog(html, 'EXPERT - Lapszabász Terminál');
}
// ==========================================
// 2. ÜGYFÉL ADATBÁZIS KEZELÉSE
// ==========================================
const CUSTOMER_DB_ID = '1AknzdB33Lb2ljXGQwfi3Lfo6kvCM8MMwCKK7tml4cZ4';

function getCustomers() {
  try {
    var ss = SpreadsheetApp.openById(CUSTOMER_DB_ID);
    var sheet = ss.getSheets()[0];
    var data = sheet.getDataRange().getValues();
    var customers = [];
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] !== "") {
        customers.push({
          rowIdx: i + 1, nev: data[i][0], cegnev: data[i][1], adoszam: data[i][2],
          cim: data[i][3], kapcsolat: data[i][4], telefon: data[i][5], email: data[i][6],
          kedvezmeny: data[i][7], fizetes: data[i][8], megjegyzes: data[i][9]
        });
      }
    }
    return customers;
  } catch(e) { return []; }
}

function saveOrUpdateCustomer(customerData) {
  var ss = SpreadsheetApp.openById(CUSTOMER_DB_ID);
  var sheet = ss.getSheets()[0];
  var rowData = [
    customerData.nev, customerData.cegnev, customerData.adoszam, customerData.cim,
    customerData.kapcsolat, customerData.telefon, customerData.email,
    customerData.kedvezmeny, customerData.fizetes, customerData.megjegyzes
  ];
  if (customerData.rowIdx && customerData.rowIdx > 0) {
    sheet.getRange(customerData.rowIdx, 1, 1, 10).setValues([rowData]);
    return "Ügyfél adatai sikeresen frissítve!";
  } else {
    sheet.appendRow(rowData);
    return "Új ügyfél sikeresen elmentve!";
  }
}

// ==========================================
// 3. PROJEKT ADATBÁZIS ÉS DRIVE MAPPA KEZELÉSE
// ==========================================
const PROJECT_DB_ID = '1I03MmOIIKvdqN6cSmMFpck8wvBukk06qQYvf6fKZXjI';
const DRIVE_PARENT_FOLDER_ID = '1cKobQBpMmVaD_0KStrSyQ8h0Dt8xLewF';

function getProjectData(customerName) {
  try {
    var ss = SpreadsheetApp.openById(PROJECT_DB_ID);
    var sheet = ss.getSheets()[0];
    var data = sheet.getDataRange().getValues();
    
    var maxId = 0;
    var customerProjects = [];
    
    for (var i = 1; i < data.length; i++) {
      var rawId = data[i][0].toString().trim();
      var cust = data[i][1].toString().trim();
      if (rawId === "") continue;
      
      var numStr = rawId.replace(/[^0-9]/g, '');
      var num = parseInt(numStr, 10);
      if (!isNaN(num) && num > maxId) { maxId = num; }
      if (cust === customerName) { customerProjects.push(rawId); }
    }
    return { maxId: maxId, projects: customerProjects };
  } catch(e) { return { maxId: 0, projects: [] }; }
}

function toggleProjectStatusInDB(oldId, newId, customerName) {
  try {
    var ss = SpreadsheetApp.openById(PROJECT_DB_ID);
    var sheet = ss.getSheets()[0];
    var data = sheet.getDataRange().getValues();
    var dateStr = new Date().toLocaleString('hu-HU');
    
    var found = false;
    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString().trim() === oldId && data[i][1].toString().trim() === customerName) {
        sheet.getRange(i + 1, 1).setValue(newId);
        sheet.getRange(i + 1, 3).setValue(dateStr);
        found = true; break;
      }
    }
    if (!found) { sheet.appendRow([newId, customerName, dateStr]); }
    
    var numericId = newId.replace(/[^0-9]/g, '');
    if (numericId !== "") {
      var parentFolder = DriveApp.getFolderById(DRIVE_PARENT_FOLDER_ID);
      var folders = parentFolder.getFolders();
      var folderExists = false;
      var searchPrefix = numericId + "_";
      
      while (folders.hasNext()) {
        var folder = folders.next();
        if (folder.getName().startsWith(searchPrefix)) { folderExists = true; break; }
      }
      if (!folderExists) {
        var newFolderName = numericId + "_" + customerName;
        parentFolder.createFolder(newFolderName);
      }
    }
    return newId;
  } catch(e) { return null; }
}

// ==========================================
// 4. SZABÁSZAT ADATBÁZIS LEKÉRDEZÉSEK ÉS MENTÉS
// ==========================================
const MATERIAL_DB_ID = '1UD32pKdWt9mfiHCSK7E6KMptOZdzzw2nwVZZGpzX7ko';
const EDGE_DB_ID = '1vJwGkRo3QkIgWBVHoqgarnV7-C1y4oG4lwa-1UmpZf0';
const OSSZESITETT_DB_ID = '14vxMGpN-6vZA30NA6ZrKwYPJEAwEp-Yd4hedYzCnZHk'; // A céltábla ID-ja
const MUNKADIJAK_DB_ID = '1JydZzVYlKPnQYnYePYZ-9yGfjEY0xim-bCnRsJ6gMYI';
const MUNKAFOLYAMAT_DB_ID = '14RRVHHp9h8bTpUfEjmmkc3p6WrhDAaBLNk8cHVw1Hx0';

function getMaterialList() {
  try {
    var ss = SpreadsheetApp.openById(MATERIAL_DB_ID); 
    var sheet = ss.getSheets()[0]; 
    var data = sheet.getDataRange().getValues();
    
    var list = [];
    var db = {};
    
    // A(0)=Kód, B(1)=Név, C(2)=Hossz, D(3)=Szél, E(4)=Vastagság, F(5)=Erezett, G(6)=Ár, H(7)=..., I(8)=Alap élzáró
    for (var i = 1; i < data.length; i++) {
      var key = data[i][0] ? data[i][0].toString().trim() : "";
      if (key !== "") {
        list.push(key);
        db[key] = {
          nev: data[i][1] || "",
          tablaHossz: parseFloat(data[i][2]) || 0,
          tablaSzel: parseFloat(data[i][3]) || 0,
          vastagsag: data[i][4] || "",
          erezett: data[i][5] || "",
          ar: parseFloat(data[i][6]) || 0,
          alapElzaro: data[i][8] || ""
        };
      }
    }
    return { keys: list, db: db };
  } catch(e) {
    return { keys: [], db: {} };
  }
}

function getEdgeColorList() {
  try {
    var ss = SpreadsheetApp.openById(EDGE_DB_ID);
    var sheet = ss.getSheetByName('Élzáróanyagok');
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];
    var data = sheet.getRange(2, 11, lastRow - 1, 1).getValues();
    var list = [];
    for (var i = 0; i < data.length; i++) {
      var val = data[i][0].toString().trim();
      if (val !== "" && val !== "-" && list.indexOf(val) === -1) list.push(val);
    }
    return list;
  } catch(e) { return []; }
}

function getEdgeDropdownData() {
  try {
    var ss = SpreadsheetApp.openById(EDGE_DB_ID);
    var sheet = ss.getSheetByName('Élzáróanyagok');
    var lastRow = sheet.getLastRow();
    var res = { szinkod: [], szelesseg: [], vastagsag: [], felulet: [], beszallito: [], beszkodo: [] };
    if (lastRow < 2) return res;
    var data = sheet.getRange(2, 2, lastRow - 1, 7).getValues();
    for (var i = 0; i < data.length; i++) {
      if (data[i][0] && res.szinkod.indexOf(data[i][0].toString().trim()) === -1) res.szinkod.push(data[i][0].toString().trim());
      if (data[i][1] && res.szelesseg.indexOf(data[i][1].toString().trim()) === -1) res.szelesseg.push(data[i][1].toString().trim());
      if (data[i][2] && res.vastagsag.indexOf(data[i][2].toString().trim()) === -1) res.vastagsag.push(data[i][2].toString().trim());
      if (data[i][3] && res.felulet.indexOf(data[i][3].toString().trim()) === -1) res.felulet.push(data[i][3].toString().trim());
      if (data[i][5] && res.beszallito.indexOf(data[i][5].toString().trim()) === -1) res.beszallito.push(data[i][5].toString().trim());
      if (data[i][6] && res.beszkodo.indexOf(data[i][6].toString().trim()) === -1) res.beszkodo.push(data[i][6].toString().trim());
    }
    return res;
  } catch(e) { return res; }
}

function saveNewEdge(data) {
  try {
    var ss = SpreadsheetApp.openById(EDGE_DB_ID);
    var sheet = ss.getSheetByName('Élzáróanyagok');
    
    // A cikkszámnál (A oszlop) meghagytam a kötőjelet, mert az a belső azonosító
    var cikkszam = data.szinkod + "_" + data.szelesseg + "/" + data.vastagsag + "_" + data.felulet;
    
    // VÁLTOZÁS ITT: _ elválasztó eltávolítása a K oszlopból (Színkód + Felület közvetlenül)
    var colK = data.szinkod + data.felulet; // pl. W980ST2
    // (Ha esetleg egy szóközt szeretnél közéjük, akkor használd ezt: var colK = data.szinkod + " " + data.felulet; )
    
    var odaadjukSzoveg = data.odaadjuk ? "igen" : "nem";
    var rowData = [
      cikkszam, data.szinkod, data.szelesseg, data.vastagsag, data.felulet,
      data.ar, data.beszallito, data.beszkodo, odaadjukSzoveg, "", colK
    ];
    sheet.appendRow(rowData);
    return { success: true, newEdgeColor: colK, msg: "Új élzáró sikeresen mentve: " + colK };
  } catch(e) { return { success: false, msg: "Hiba történt a mentés során: " + e }; }
}

// ÚJ EXPORTÁLÓ FUNKCIÓ AZ ÖSSZESÍTETT TÁBLÁBA!
function saveToOsszesitett(dataRows) {
  try {
    var ss = SpreadsheetApp.openById(OSSZESITETT_DB_ID);
    var sheet = ss.getSheets()[0];
    if (dataRows && dataRows.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, dataRows.length, dataRows[0].length).setValues(dataRows);
    }
    return { success: true };
  } catch (e) {
    return { success: false, msg: e.toString() };
  }
}

function getEgyebMunkak() {
  try {
    var ss = SpreadsheetApp.openById(MUNKADIJAK_DB_ID);
    var sheet = ss.getSheetByName('Egyéb');
    if (!sheet) return [];
    
    var data = sheet.getDataRange().getValues();
    var munkak = [];
    
    for (var i = 1; i < data.length; i++) {
      var nev = data[i][0] ? data[i][0].toString().trim() : "";
      var ar = parseFloat(data[i][1]) || 0;
      var egyseg = data[i][2] ? data[i][2].toString().trim() : "db";
      
      if (nev !== "") {
        munkak.push({ nev: nev, ar: ar, egyseg: egyseg });
      }
    }
    return munkak;
  } catch(e) {
    return [];
  }
}

function getCncMunkak() {
  try {
    var ss = SpreadsheetApp.openById(MUNKADIJAK_DB_ID);
    var sheet = ss.getSheetByName('CNC');
    if (!sheet) return [];
    
    var data = sheet.getDataRange().getValues();
    var munkak = [];
    
    for (var i = 1; i < data.length; i++) {
      var nev = data[i][0] ? data[i][0].toString().trim() : "";
      var ar = parseFloat(data[i][1]) || 0;
      var egyseg = data[i][2] ? data[i][2].toString().trim() : "db";
      
      if (nev !== "") {
        munkak.push({ nev: nev, ar: ar, egyseg: egyseg });
      }
    }
    return munkak;
  } catch(e) {
    return [];
  }
}

function getMunkafolyamatok() {
  try {
    var ss = SpreadsheetApp.openById(MUNKAFOLYAMAT_DB_ID);
    var sheet = ss.getSheets()[0]; // Az első munkalapot olvassa
    if (!sheet) return [];
    
    var data = sheet.getDataRange().getValues();
    var lista = [];
    
    // 1. sortól indul (fejléc kihagyása). 
    // A oszlop (data[i][0]) = Munkafolyamat megnevezése
    // B oszlop (data[i][1]) = Munkafolyamat kódja
    // C oszlop (data[i][2]) = Súly (Prioritás) - ÚJ!
    for (var i = 1; i < data.length; i++) {
      var nev = data[i][0] ? data[i][0].toString().trim() : "";
      var kod = data[i][1] ? data[i][1].toString().trim() : "";
      var suly = parseFloat(data[i][2]); // Beolvassuk a C oszlopot
      
      // Ha a kód véletlenül üres lenne, biztonsági okokból megkapja a nevet
      if (kod === "" && nev !== "") {
        kod = nev;
      }

      // Ha nincs megadva súly az Excelben, vagy nem szám, a végére soroljuk (100-as súly)
      if (isNaN(suly)) {
        suly = 100;
      }
      
      if (nev !== "") {
        // Itt adjuk hozzá a "suly" paramétert is a listához, hogy a HTML használni tudja!
        lista.push({ kod: kod, nev: nev, suly: suly });
      }
    }
    return lista;
  } catch(e) {
    return [];
  }
}

// --- Élzárási munkadíjak lekérése (Munkadíjak -> Élzárás fül) ---
function getElzarasMunkadijak() {
  try {
    var ss = SpreadsheetApp.openById(MUNKADIJAK_DB_ID);
    var sheet = ss.getSheetByName('Élzárás');
    if (!sheet) return {};
    var data = sheet.getDataRange().getValues();
    var arak = {};
    for (var i = 1; i < data.length; i++) {
      var tipus = data[i][0] ? data[i][0].toString().trim().replace('.', ',') : "";
      var ar = parseFloat(data[i][1]) || 0;
      if (tipus !== "") {
        arak[tipus] = ar;
      }
    }
    return arak;
  } catch(e) {
    return {};
  }
}

// --- ÚJ: Élzáró anyag árak lekérése (élzáróanyagok -> Élzáróanyagok fül) ---
// --- Élzáró anyag árak lekérése (Cikkszámmal együtt!) ---
function getElzaroAnyagArak() {
  try {
    var ss = SpreadsheetApp.openById(EDGE_DB_ID);
    var sheet = ss.getSheetByName('Élzáróanyagok');
    if (!sheet) return [];
    var data = sheet.getDataRange().getValues();
    var lista = [];
    for (var i = 1; i < data.length; i++) {
      lista.push({
        cikkszam: data[i][0] ? data[i][0].toString().trim() : "", // A oszlop (ÚJ!)
        szinK: data[i][10] ? data[i][10].toString().trim() : "", 
        vastagsag: data[i][3] ? data[i][3].toString().replace(',', '.') : "", 
        szelesseg: data[i][2] ? data[i][2].toString().trim() : "", 
        ar: parseFloat(data[i][5]) || 0 
      });
    }
    return lista;
  } catch(e) { return []; }
}

// --- ÚJ: Mentés a MASTER Rendelés nyilvántartásba ---
const MASTER_DB_ID = '1xapt7mEQDPGDpy7gHrwyP-qWYwdCcGXS_0d3yx_p9Xg'; // <--- FIGYELEM: Ezt cseréld ki az Új-Expert_Rendelés nyilvántartás fájl ID-jára!!!

function saveToMaster(dataRows) {
  try {
    var ss = SpreadsheetApp.openById(MASTER_DB_ID);
    var sheet = ss.getSheetByName('Adatbázis_MASTER'); // Biztosítsd, hogy ez a munkalap neve!
    if (dataRows && dataRows.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, dataRows.length, dataRows[0].length).setValues(dataRows);
    }
    return { success: true };
  } catch (e) {
    return { success: false, msg: e.toString() };
  }
}

function elzarasTerminalMegnyitasa() {
  var html = HtmlService.createHtmlOutputFromFile('Elzaras')
      .setWidth(1550)
      .setHeight(850);
  
  SpreadsheetApp.getUi().showModalDialog(html, 'EXPERT - Élzárási Terminál');
}
// ==========================================
// ÚJ: PROJEKT MAPPÁK ÉS DOKUMENTUMOK GENERÁLÁSA
// ==========================================

function generateProjectDocuments(docData) {
  try {
    // Óra és perc kinyerése az elnevezéshez (pl. 09 óra 32 percnél: _0932)
    var timestamp = Utilities.formatDate(new Date(), "Europe/Budapest", "_HHmm");
    var parentFolder = DriveApp.getFolderById(DRIVE_PARENT_FOLDER_ID);
    var searchPrefix = docData.orderId + "_"; // pl. 1234_
    var folders = parentFolder.getFolders();
    var projectFolder = null;
    
    // 1. Mappa keresése vagy létrehozása
    while (folders.hasNext()) {
      var folder = folders.next();
      if (folder.getName().startsWith(searchPrefix) || folder.getName().startsWith("Aj_" + searchPrefix) || folder.getName().startsWith("Psz_" + searchPrefix)) { 
        projectFolder = folder; 
        break; 
      }
    }
    
    if (!projectFolder) {
      // Ha nincs meg a mappa, létrehozzuk: pl. Psz_1234_KovacsBela
      var folderName = docData.orderId + "_" + docData.customerName.replace(/[^a-zA-Z0-9\s-]/g, '').trim();
      projectFolder = parentFolder.createFolder(folderName);
    }

    // 2. MŰHELYI FEDLAP (PDF) GENERÁLÁSA
    var template = HtmlService.createTemplateFromFile('Workshop_fedlap');
    template.orderId = docData.formattedOrderId;
    template.customerName = docData.customerName;
    template.dateStr = new Date().toLocaleString('hu-HU');
    template.totalDb = docData.stats.totalDb;
    template.totalM2 = docData.stats.totalM2.toFixed(2).replace('.', ',');
    template.totalFm = docData.stats.totalFm.toFixed(2).replace('.', ',');
    template.hasDuplung = docData.stats.hasDuplung;
    template.hasCnc = docData.stats.hasCnc;
    template.erpGroups = docData.erpGroups;
    
    var pdfBlob = template.evaluate().getAs('application/pdf');
    pdfBlob.setName('UZEMI_RAKATLAP_' + docData.formattedOrderId + timestamp + '.pdf');
    projectFolder.createFile(pdfBlob);

    // 3. IRODAI ÖSSZESÍTŐ (GOOGLE SHEET) LÉTREHOZÁSA - IDŐBÉLYEGGEL ELLÁTVA
    var spreadsheetName = 'ÖSSZESÍTŐ_' + docData.formattedOrderId + timestamp + ' - ' + docData.customerName;
    var newSpreadsheet = SpreadsheetApp.create(spreadsheetName);
    var targetDriveFile = DriveApp.getFileById(newSpreadsheet.getId());
    targetDriveFile.moveTo(projectFolder); // Átmozgatjuk a projekt mappába
    
    // A) Irodai Pénzügyi Összesítő Fül
    var summarySheet = newSpreadsheet.getSheets()[0];
    summarySheet.setName('Irodai Elszámolás');
    summarySheet.setColumnWidth(1, 250); summarySheet.setColumnWidth(2, 150); summarySheet.setColumnWidth(3, 150);
    
    var summaryData = [
      ['DOKUMENTUM TÍPUSA', 'Irodai Pénzügyi Összesítő', ''],
      ['Projektszám', docData.formattedOrderId, ''],
      ['Ügyfél neve', docData.customerName, ''],
      ['Dátum', new Date().toLocaleString('hu-HU'), ''],
      ['', '', ''],
      ['KÖLTSÉG KATEGÓRIA', 'MENNYISÉG', 'NETTÓ ÖSSZEG (Ft)'],
      ['Laptermékek (Szabászat)', docData.stats.totalM2.toFixed(2).replace('.', ',') + ' m²', docData.costs.anyag],
      ['Élzáróanyagok', docData.stats.totalFm.toFixed(2).replace('.', ',') + ' fm', docData.costs.elzaroAnyag],
      ['Munkadíjak (Élzárás + CNC + Egyéb)', '-', docData.costs.munkadijak],
      ['', '', ''],
      ['ÖSSZESEN NETTÓ:', '', docData.costs.anyag + docData.costs.elzaroAnyag + docData.costs.munkadijak]
    ];
    
    summarySheet.getRange(1, 1, summaryData.length, 3).setValues(summaryData);
    summarySheet.getRange("A6:C6").setBackground("#f3f4f6").setFontWeight("bold");
    summarySheet.getRange("A11:C11").setBackground("#fef3c7").setFontWeight("bold").setFontSize(14);
    
    // B) Tételes Adattár Fül (A teljes szabásjegyzék nyers adatai)
    var rawSheet = newSpreadsheet.insertSheet('Tételes Adattár');
    if (docData.rawItems && docData.rawItems.length > 0) {
      rawSheet.getRange(1, 1, docData.rawItems.length, docData.rawItems[0].length).setValues(docData.rawItems);
    }
    
    return { success: true, folderUrl: projectFolder.getUrl() };
  } catch(e) {
    return { success: false, msg: e.toString() };
  }
}

// ==========================================
// ÚJ: AJÁNLATBÓL MEGRENDELÉS KONVERTÁLÓ
// ==========================================
// Ezt később meghívhatod a műszerfalról, ha egy projektet átváltotok!
function convertOfferToOrder(numericId, customerName) {
  try {
    var parentFolder = DriveApp.getFolderById(DRIVE_PARENT_FOLDER_ID);
    var folders = parentFolder.getFolders();
    var oldPrefix = "Aj_" + numericId;
    var newPrefix = "Psz_" + numericId;
    
    while (folders.hasNext()) {
      var folder = folders.next();
      var folderName = folder.getName();
      if (folderName.includes(numericId)) {
        // Átnevezzük a mappát
        var newFolderName = folderName.replace("Aj_", "").replace("AJ_", "");
        folder.setName(newFolderName);
        
        // Végigmegyünk a mappában lévő fájlokon (PDF-ek, Excel-ek) és azokat is átnevezzük
        var files = folder.getFiles();
        while (files.hasNext()) {
          var file = files.next();
          file.setName(file.getName().replace("Aj_", "").replace("AJ_", ""));
        }
        return "Sikeres konverzió! A mappa és a fájlok nevei frissítve lettek.";
      }
    }
    return "Nem találtam meg a mappát a konvertáláshoz.";
  } catch(e) { return "Hiba: " + e.toString(); }
}