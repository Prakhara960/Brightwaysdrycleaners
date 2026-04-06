const SS = SpreadsheetApp.getActiveSpreadsheet();

function doGet() {
  return HtmlService.createTemplateFromFile('index').evaluate()
    .setTitle('Brightways POS Pro')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// Check Login
function checkLogin(user, pass) {
  const sheet = SS.getSheetByName("Users");
  const data = sheet.getDataRange().getValues();
  return data.some(row => row[0] === user && row[1] === pass);
}

// Fetch Everything Dynamically
function getAppData() {
  const orders = SS.getSheetByName("Orders").getDataRange().getValues().slice(1);
  const items = SS.getSheetByName("Items").getDataRange().getValues().slice(1);
  
  const now = new Date().getTime();
  const updatedOrders = orders.map(row => {
    let status = row[8];
    const bookingTime = new Date(row[11]).getTime(); // Timestamp column
    const diffHours = (now - bookingTime) / (1000 * 60 * 60);

    // Auto Status Logic
    if (status === "Pending" && diffHours >= 3) status = "InProgress";
    if (status === "InProgress" && diffHours >= 36) status = "Completed"; // 1.5 Days = 36 Hours
    
    return [...row.slice(0, 8), status, ...row.slice(9)];
  });

  return { orders: updatedOrders.reverse(), items: items };
}

function saveOrder(p) {
  const sheet = SS.getSheetByName("Orders");
  const id = "BW-" + Math.floor(1000 + Math.random() * 9000);
  const ts = new Date().toISOString();
  const otp = Math.floor(1000 + Math.random() * 9000);
  
  sheet.appendRow([id, new Date().toLocaleDateString(), p.name, p.mobile, p.items, p.total, p.paid, p.due, "Pending", p.mode, otp, ts]);
  return { id, otp };
}

function updateStatus(id, newStatus) {
  const sheet = SS.getSheetByName("Orders");
  const data = sheet.getDataRange().getValues();
  for(let i=1; i<data.length; i++) {
    if(data[i][0] === id) {
      sheet.getRange(i+1, 9).setValue(newStatus);
      return true;
    }
  }
}
