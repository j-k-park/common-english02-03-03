// Set the ID of the spreadsheet where you want to store the data.
// If you leave it empty, a new spreadsheet will be created automatically.
const SPREADSHEET_ID = ""; // Optional: "YOUR_SPREADSHEET_ID_HERE";
const SHEET_NAME = "Submissions";

// This function handles POST requests, used for submitting student answers.
function doPost(e) {
  try {
    const sheet = getSheet();
    
    // Define headers for the spreadsheet.
    const headers = [
      "timestamp", "studentId", "studentName", 
      "mcq1", "mcq2", "mcq3", 
      "saq1", "saq2"
    ];
    
    // If the sheet is empty, add the headers.
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(headers);
    }
    
    const newRow = headers.map(header => {
      if (header === "timestamp") {
        return new Date();
      }
      return e.parameter[header] || ""; // Get value from request, or empty string if not present
    });
    
    sheet.appendRow(newRow);
    
    // Return a success response.
    return ContentService
      .createTextOutput(JSON.stringify({ "result": "success" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    // Return an error response if something goes wrong.
    return ContentService
      .createTextOutput(JSON.stringify({ "result": "error", "error": error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// This function handles GET requests, used for fetching all submission data.
function doGet(e) {
  try {
    // Check if the request is to read data.
    if (e.parameter.action === 'read') {
      const sheet = getSheet();
      const data = sheet.getDataRange().getValues();
      const headers = data.shift(); // Remove header row and store it
      
      // Convert the 2D array of data into an array of objects.
      const jsonData = data.map(row => {
        const obj = {};
        headers.forEach((header, index) => {
          // Format timestamp for better readability
          if (header === "timestamp" && row[index] instanceof Date) {
             obj[header] = row[index].toISOString();
          } else {
             obj[header] = row[index];
          }
        });
        return obj;
      });
      
      // Return the data as a JSON string.
      return ContentService
        .createTextOutput(JSON.stringify(jsonData))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    // Default response for other GET requests.
    return ContentService
      .createTextOutput(JSON.stringify({ "result": "error", "error": "Invalid action" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ "result": "error", "error": error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// Helper function to get the spreadsheet and sheet.
function getSheet() {
  let spreadsheet;
  if (SPREADSHEET_ID) {
    // If an ID is provided, open that spreadsheet.
    spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  } else {
    // Otherwise, use the active spreadsheet (the one this script is bound to).
    spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet) {
      // If no active spreadsheet, create a new one.
      spreadsheet = SpreadsheetApp.create("Student Submissions");
      console.log(`Created new spreadsheet with ID: ${spreadsheet.getId()}`);
      console.log(`Please add this ID to the SPREADSHEET_ID variable in the script if you want to reuse it.`);
    }
  }

  let sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) {
    // If the sheet doesn't exist, create it.
    sheet = spreadsheet.insertSheet(SHEET_NAME);
  }
  return sheet;
}
