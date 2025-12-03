//ini buat di google script



function doPost(e){
const sheetw = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('test_script');
var newrow=sheetw.getLastRow()+1;
var rowData=[
new Date,
String(e.parameter.name),
String(e.parameter.email),
String(e.parameter.message),
];

var shyl=[rowData];

var cok =sheetw.getRange(newrow,1,1,rowData.length);
cok.setValues(shyl);
return ContentService.createTextOutput("saved"+rowData);
};


function doGet(e) {
  const sheetw = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('test_script');
  
  // Get all data from the sheet, starting from the second row (assuming the first row is headers)
  // Ensure the sheet is not empty before attempting to read data
  const lastRow = sheetw.getLastRow();
  const lastColumn = sheetw.getLastColumn();
  
  if (lastRow < 2 || lastColumn === 0) {
    // If only headers or empty, return an empty array
    const jsonOutput = JSON.stringify([]);
    return ContentService.createTextOutput(jsonOutput).setMimeType(ContentService.MimeType.JSON);
  }
  
  // Get all values from the sheet
  const range = sheetw.getRange(2, 1, lastRow - 1, lastColumn); // Start from row 2
  const values = range.getValues();
  
  // Convert the array of arrays into a JSON string
  const jsonOutput = JSON.stringify(values);
  
  // Return the JSON data to the client
  return ContentService.createTextOutput(jsonOutput).setMimeType(ContentService.MimeType.JSON);
}
