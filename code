const SHEET_ID = "1zPSJrtjv4cZiyGaSuRxBA4bYzMwJeZ9r_stDUbDuQB8";
const FOLDER_ID = "1N-mI6QYN4TXxYrl1vhgoddS4bimbL4Pm";

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("QR & Image Dashboard")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSheetNames() {
  return SpreadsheetApp.openById(SHEET_ID)
    .getSheets()
    .map(s => s.getName());
}

function getSheetData(name) {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(name);
  if (!sh || sh.getLastRow() === 0) return [];
  const data = sh.getDataRange().getDisplayValues();

  if (name === "QR_GENERATOR" && data.length) {
    const headers = data[0].slice();
    let textIdx = headers.indexOf("TEXT");
    let qrIdx = headers.indexOf("QR");

    if (textIdx === -1) textIdx = 0;
    if (qrIdx === -1) {
      headers.push("QR");
      qrIdx = headers.length - 1;
    }

    const out = [headers];

    for (let i = 1; i < data.length; i++) {
      const row = data[i].slice();
      while (row.length < headers.length) row.push("");

      const txt = row[textIdx] || "";
      if (txt && !row[qrIdx]) {
        row[qrIdx] = "https://api.qrserver.com/v1/create-qr-code/?size=140x140&data=" + encodeURIComponent(txt);
      }
      out.push(row);
    }
    return out;
  }

  return data;
}

function saveQR(data) {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName("QR_GENERATOR");
  if (!sh) throw new Error("Sheet 'QR_GENERATOR' not found.");

  data.forEach(d => {
    if (!d) return;
    const nextRow = sh.getLastRow() + 1;
    const formula = '=IMAGE("https://api.qrserver.com/v1/create-qr-code/?size=140x140&data=" & ENCODEURL(A' + nextRow + '))';
    sh.appendRow([d, new Date(), formula]);
  });

  return true;
}

function getQRImages() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName("QR_IMAGE");
  if (!sh || sh.getLastRow() === 0) return [];
  return sh.getDataRange().getDisplayValues();
}

function syncImages() {
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName("QR_IMAGE");
  if (!sheet) throw new Error("Sheet 'QR_IMAGE' not found.");

  const lastRow = sheet.getLastRow();
  const existing = lastRow > 1
    ? sheet.getRange(2, 2, lastRow - 1, 1).getValues().flat()
    : [];

  const files = folder.getFiles();

  while (files.hasNext()) {
    const f = files.next();
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    const fileId = f.getId();
    const directUrl = "https://drive.google.com/uc?export=view&id=" + fileId;

    if (!existing.includes(directUrl)) {
      sheet.appendRow([f.getName(), directUrl, new Date()]);
    }
  }

  return true;
}

const formConfig = {
  Present_MP: ['ID'],
  MP_Deployment: ['ID', 'Function'],
  PDA_Issue: ['ID', 'PDA_TAG'],
  PDA_Return: ['ID', 'PDA_TAG'],
  Equipment_Issue: ['ID', 'Equipment_tag'],
  CD_In: ['ID', 'Dep._From'],
  CD_Out: ['ID', 'Dep._TO'],
  Mixed_ASN_Transfer_Box: ['BOX'],
  Open_TXW: ['BOX'],
  BT_Box: ['BOX'],
  Expiry: ['GTIN', 'PID'],
  Floor_ASN_Remarks: ['ASN', 'GTIN', 'Qty', 'ISSUE', 'Remarks', 'Addition_Comment'],
  Image_Upload: ['ID', 'Image']
};

function saveForm(rows, type) {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName("DAILY_WORK");
  if (!sh) throw new Error("Sheet 'DAILY_WORK' not found.");

  const headers = formConfig[type] || [];

  rows.forEach(r => {
    const rowData = [new Date(), type];
    headers.forEach((fieldName, idx) => {
      rowData.push(r[idx] || '');
    });
    sh.appendRow(rowData);
  });

  return true;
}

function uploadImage(base64, name) {
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const blob = Utilities.newBlob(
    Utilities.base64Decode(base64),
    "image/png",
    name
  );

  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const fileId = file.getId();
  const directUrl = "https://drive.google.com/uc?export=view&id=" + fileId;

  try {
    SpreadsheetApp.openById(SHEET_ID)
      .getSheetByName("QR_IMAGE")
      .appendRow([name, directUrl, new Date()]);
  } catch (e) {
    Logger.log("QR_IMAGE error: " + e);
  }

  return directUrl;
}

function getDashboardData() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName("DAILY_WORK");
  if (!sh || sh.getLastRow() === 0) return [];
  return sh.getDataRange().getDisplayValues();
}

function getFormTypes() {
  return [
    "Present_MP",
    "MP_Deployment",
    "PDA_Issue",
    "PDA_Return",
    "Equipment_Issue",
    "CD_In",
    "CD_Out",
    "Mixed_ASN_Transfer_Box",
    "Open_TXW",
    "BT_Box",
    "Expiry",
    "Floor_ASN_Remarks",
    "Image_Upload"
  ];
}
