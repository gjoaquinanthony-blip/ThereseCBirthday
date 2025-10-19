/**
 * Apps Script for Therese's Birthday RSVP
 * - Put this code in Extensions → Apps Script (bound to the Google Sheet 'Birthday RSVP List')
 * - Sheet should have headers in the first row: Name | Attendance | Message | Timestamp
 *
 * Deploy: Deploy -> New deployment -> Web app
 * Execute as: Me
 * Who has access: Anyone
 * Copy the Web App URL and paste it into index.html (scriptURL constant)
 */

const sheetName = 'Sheet1'; // change if your sheet tab has a different name

function doGet(e){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const rows = sheet.getDataRange().getValues();
  const out = [];
  for(var i=1;i<rows.length;i++){
    out.push({
      name: rows[i][0],
      attendance: rows[i][1],
      message: rows[i][2],
      timestamp: rows[i][3] ? rows[i][3].toString() : ''
    });
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e){
  try{
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    var data = {};
    if(e.postData && e.postData.contents){
      data = JSON.parse(e.postData.contents);
    } else if(e.parameter){
      data.name = e.parameter.name;
      data.attendance = e.parameter.attendance;
      data.message = e.parameter.message;
    }
    sheet.appendRow([data.name || '', data.attendance || '', data.message || '', new Date()]);
    return ContentService.createTextOutput(JSON.stringify({status:'success'})).setMimeType(ContentService.MimeType.JSON);
  } catch(err){
    return ContentService.createTextOutput(JSON.stringify({status:'error', message: err.message})).setMimeType(ContentService.MimeType.JSON);
  }
}
