/**
 * Új Dokumentumot hoz létre a megadott mappában a kódokkal.
 */
function Expert_Mentes_Inditasa() {
  const folderId = '1h_pEOt5stbuaPzLQ7JzktSvvTiJTfilD';
  
  try {
    const folder = DriveApp.getFolderById(folderId);
    const timestamp = Utilities.formatDate(new Date(), "Europe/Budapest", "yyyy.MM.dd HH:mm");
    const fileName = "Expert Mentés - " + timestamp;
    
    // Új dokumentum létrehozása
    const doc = DocumentApp.create(fileName);
    const docFile = DriveApp.getFileById(doc.getId());
    
    // Áthelyezés a mappába
    docFile.moveTo(folder);
    
    const body = doc.getBody();
    body.appendParagraph("EXPERT PROJEKT BIZTONSÁGI MENTÉS").setHeading(DocumentApp.ParagraphHeading.HEADING1);
    body.appendParagraph("Készült: " + timestamp);
    body.appendHorizontalRule();

    const scriptId = ScriptApp.getScriptId();
    const url = "https://script.googleapis.com/v1/projects/" + scriptId + "/content";
    const options = {
      "method": "get",
      "headers": {"Authorization": "Bearer " + ScriptApp.getOAuthToken()},
      "muteHttpExceptions": true
    };
    
    const response = UrlFetchApp.fetch(url, options);
    const json = JSON.parse(response.getContentText());
    
    if (json.files) {
      json.files.forEach(file => {
        if (file.type === 'SERVER_JS' || file.type === 'HTML') {
          const ext = (file.type === 'SERVER_JS') ? '.gs' : '.html';
          body.appendParagraph("Fájl: " + file.name + ext).setHeading(DocumentApp.ParagraphHeading.HEADING2);
          const codeText = body.appendParagraph(file.source);
          codeText.setFontFamily("Courier New").setFontSize(8);
          body.appendHorizontalRule();
        }
      });
    }
    
    doc.saveAndClose();
    console.log("Sikeres mentés! Új fájl: " + fileName);
    
  } catch (e) {
    console.error("Hiba történt: " + e.toString());
  }
}