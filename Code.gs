// --- 1. HANDLE GET REQUESTS (Retrieve Data from Sheet) ---
function doGet(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var data = sheet.getDataRange().getValues();
    
    // If the sheet is empty or only has headers
    if (data.length <= 1) {
      return ContentService.createTextOutput(JSON.stringify({ status: "success", data: [] }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    var headers = data[0];
    var jsonArray = [];
    
    // Loop through rows (skipping header) to create objects
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var record = {};
      for (var j = 0; j < headers.length; j++) {
        record[headers[j]] = row[j];
      }
      jsonArray.push(record);
    }
    
    return ContentService.createTextOutput(JSON.stringify({ status: "success", data: jsonArray }))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// --- 2. HANDLE POST REQUESTS (Send/Save Data to Sheet) ---
function doPost(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    
    // Parse the incoming JSON payload safely
    var jsonString = e.postData.contents;
    var data = JSON.parse(jsonString);
    
    // Extract variables sent from your HTML/JavaScript frontend
    var name = data.name || "Unknown";
    var role = data.role || "Not Specified";
    var timestamp = new Date(); // Adds a timestamp for tracking
    
    // Append a new row to the Google Sheet
    sheet.appendRow([timestamp, name, role]);
    
    // Send successful response back to the client
    return ContentService.createTextOutput(JSON.stringify({ status: "success", message: "Data added successfully!" }))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}