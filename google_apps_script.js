/**
 * Alliance Leads - Google Apps Script OCR Extractor
 * 
 * Instructions:
 * 1. Open your master Google Sheet.
 * 2. Click Extensions -> Apps Script.
 * 3. Delete any code in the editor, and paste this entire script.
 * 4. On the left pane of Apps Script, click the "+" icon next to "Services".
 * 5. Find "Drive API" in the list, select it, and click "Add".
 * 6. Click Save (floppy disk icon) or press Ctrl+S.
 * 7. Refresh your Google Sheet. You will see a new menu: "Alliance Leads".
 * 8. Select "Sync Leads from Drive" to run the extraction!
 */

// CONFIGURATION: Enter your Google Drive Folder ID here (from the folder URL).
// If left as "YOUR_FOLDER_ID_HERE", the script will prompt you for it on first run.
var DRIVE_FOLDER_ID = "1bzQNLbqShNMa9lWGljSrrGAgkGxxpPfH";

/**
 * Creates a custom menu in Google Sheets on open.
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu("Alliance Leads")
    .addItem("Sync Leads from Drive", "syncLeads")
    .addSeparator()
    .addItem("Reset Drive Folder ID", "resetFolderId")
    .addToUi();
}

/**
 * Retrieves the Folder ID. It tests the hardcoded ID, then any saved ID,
 * and if those fail, it automatically searches for a folder named "Alliance Leads".
 */
function getFolderId() {
  var userProperties = PropertiesService.getUserProperties();

  // 1. Try with hardcoded ID if set and valid
  if (DRIVE_FOLDER_ID && DRIVE_FOLDER_ID !== "YOUR_FOLDER_ID_HERE" && DRIVE_FOLDER_ID.trim() !== "") {
    try {
      DriveApp.getFolderById(DRIVE_FOLDER_ID.trim());
      return DRIVE_FOLDER_ID.trim();
    } catch (e) {
      Logger.log("Failed to open folder by hardcoded ID: " + e.toString());
    }
  }
  
  // 2. Try with saved User Property ID
  var savedId = userProperties.getProperty("DRIVE_FOLDER_ID");
  if (savedId) {
    try {
      DriveApp.getFolderById(savedId);
      return savedId;
    } catch (e) {
      Logger.log("Failed to open folder by saved ID: " + e.toString());
    }
  }
  
  // 3. Search for a folder named "Alliance Leads" as a smart fallback
  var folders = DriveApp.getFoldersByName("Alliance Leads");
  if (folders.hasNext()) {
    var folder = folders.next();
    var foundId = folder.getId();
    userProperties.setProperty("DRIVE_FOLDER_ID", foundId);
    return foundId;
  }
  
  // 4. Prompt the user as final fallback
  var ui = SpreadsheetApp.getUi();
  var response = ui.prompt(
    "Alliance Leads Setup",
    "Could not automatically locate the 'Alliance Leads' folder.\n\n" +
    "Please enter your Google Drive Folder ID (from the folder URL):",
    ui.ButtonSet.OK_CANCEL
  );
  
  if (response.getSelectedButton() == ui.Button.OK) {
    var inputId = response.getResponseText().trim();
    if (inputId) {
      try {
        DriveApp.getFolderById(inputId);
        userProperties.setProperty("DRIVE_FOLDER_ID", inputId);
        return inputId;
      } catch (e) {
        throw new Error("Invalid Folder ID entered. Please double check the ID.");
      }
    }
  }
  
  throw new Error("Folder ID is required to process screenshots.");
}

/**
 * Resets the saved Folder ID so the user can enter a new one.
 */
function resetFolderId() {
  PropertiesService.getUserProperties().deleteProperty("DRIVE_FOLDER_ID");
  SpreadsheetApp.getUi().alert("Folder ID has been reset. You will be prompted for a new one on the next sync.");
}

/**
 * Core function that scans the folder, performs OCR, parses fields, and appends rows.
 */
function syncLeads() {
  var ui = SpreadsheetApp.getUi();
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  
  // Add headers if sheet is empty
  var lastRow = sheet.getLastRow();
  if (lastRow === 0) {
    sheet.appendRow(["Name", "Date_Time", "Phone", "Email", "Course", "Qualification", "Address"]);
    lastRow = 1;
  }
  
  var folderId;
  try {
    folderId = getFolderId();
  } catch (e) {
    ui.alert("Sync Cancelled: " + e.message);
    return;
  }
  
  var folder;
  try {
    folder = DriveApp.getFolderById(folderId);
  } catch (e) {
    ui.alert("Error: Could not access Google Drive folder. Please verify the Folder ID is correct and that you have shared permissions.");
    return;
  }
  
  // Find or create "Processed" subfolder for archiving
  var archiveFolder;
  var folders = folder.getFoldersByName("Processed");
  if (folders.hasNext()) {
    archiveFolder = folders.next();
  } else {
    archiveFolder = folder.createFolder("Processed");
  }
  
  // 1. Fetch all files already in the Processed folder
  var processedFilesMap = {};
  var processedFiles = archiveFolder.getFiles();
  while (processedFiles.hasNext()) {
    var pf = processedFiles.next();
    processedFilesMap[pf.getName()] = true;
    processedFilesMap[pf.getId()] = true;
  }
  
  var files = folder.getFiles();
  var filesToProcess = [];
  
  // Find all image files that are not already processed
  while (files.hasNext()) {
    var file = files.next();
    var mime = file.getMimeType().toLowerCase();
    if (mime.indexOf("image/") !== -1) {
      var fileName = file.getName();
      var fileId = file.getId();
      if (processedFilesMap[fileName] || processedFilesMap[fileId]) {
        // Already processed, but somehow still in the main folder.
        // Try to move/archive it to clean up the main folder.
        try {
          file.moveTo(archiveFolder);
        } catch (e) {
          try { folder.removeFile(file); } catch (err) {}
        }
        continue;
      }
      filesToProcess.push(file);
    }
  }
  
  var total = filesToProcess.length;
  if (total === 0) {
    SpreadsheetApp.getActiveSpreadsheet().toast("No new screenshots found in the folder.", "Lead Sync", 5);
    return;
  }
  
  // 2. Fetch all existing sheet data to prevent duplicates
  var sheetData = sheet.getDataRange().getValues();
  var existingLeads = {};
  for (var r = 1; r < sheetData.length; r++) {
    var row = sheetData[r];
    var key = (row[0] || "").toString().trim().toLowerCase() + "_" +
              (row[1] || "").toString().trim().toLowerCase() + "_" +
              (row[2] || "").toString().trim().toLowerCase() + "_" +
              (row[3] || "").toString().trim().toLowerCase();
    existingLeads[key] = true;
  }
  
  SpreadsheetApp.getActiveSpreadsheet().toast("Processing " + total + " new screenshots...", "Lead Sync", 5);
  
  var successCount = 0;
  var skippedCount = 0;
  var failedCount = 0;
  var firstError = "";
  
  for (var i = 0; i < total; i++) {
    var file = filesToProcess[i];
    var tempFileId = null;
    try {
      // 1. Call Drive OCR by uploading a temporary Google Doc copy
      var tempFile;
      
      if (typeof Drive === 'undefined') {
        throw new Error("The 'Drive API' service has not been added to your script. On the left pane of Apps Script, click the '+' icon next to 'Services', select 'Drive API', and click 'Add'.");
      }
      
      if (typeof Drive.Files.create === "function") {
        // Drive API v3 (Modern default)
        var resourceV3 = {
          name: "temp_ocr_" + file.getName(),
          mimeType: "application/vnd.google-apps.document"
        };
        tempFile = Drive.Files.create(resourceV3, file.getBlob());
      } else if (typeof Drive.Files.insert === "function") {
        // Drive API v2 (Older version)
        var resourceV2 = {
          title: "temp_ocr_" + file.getName(),
          mimeType: file.getMimeType()
        };
        tempFile = Drive.Files.insert(resourceV2, file.getBlob(), {
          ocr: true,
          ocrLanguage: "en"
        });
      } else {
        throw new Error("Neither Drive.Files.create nor Drive.Files.insert is available.");
      }
      
      tempFileId = tempFile.id;
      
      // 2. Open temporary doc and read text content
      var doc = DocumentApp.openById(tempFileId);
      var text = doc.getBody().getText();
      
      // Close document reference before deletion
      doc.saveAndClose();
      
      // 3. Delete temporary doc
      Drive.Files.remove(tempFileId);
      tempFileId = null;
      
      // 4. Parse text using our structured layout-aware logic
      var leadInfo = parseText(text);
      
      // Check if lead already exists in sheet
      var leadKey = leadInfo.name.toLowerCase() + "_" +
                    leadInfo.dateTime.toLowerCase() + "_" +
                    leadInfo.phone.toLowerCase() + "_" +
                    leadInfo.email.toLowerCase();
                    
      if (existingLeads[leadKey]) {
        Logger.log("Lead already exists in sheet: " + leadInfo.name + " (" + leadInfo.phone + ")");
        skippedCount++;
      } else {
        // 5. Append fields to active sheet
        sheet.appendRow([
          leadInfo.name,
          leadInfo.dateTime,
          leadInfo.phone,
          leadInfo.email,
          leadInfo.course,
          leadInfo.qualification,
          leadInfo.address
        ]);
        
        // Add to existing set to prevent duplicates within the same batch
        existingLeads[leadKey] = true;
        successCount++;
      }
      
      // 6. Move the processed file to 'Processed' subfolder to prevent double-processing
      try {
        file.moveTo(archiveFolder);
      } catch (moveErr) {
        try {
          archiveFolder.addFile(file);
          folder.removeFile(file);
        } catch (err) {}
      }
      
      // Toast progress updates
      if (successCount % 3 === 0 || i === total - 1) {
        SpreadsheetApp.getActiveSpreadsheet().toast("Successfully parsed " + successCount + " of " + total + " images.", "Lead Sync", 3);
      }
      
    } catch (e) {
      Logger.log("Error processing " + file.getName() + ": " + e.toString());
      if (!firstError) {
        firstError = "Error on file '" + file.getName() + "': " + e.toString();
      }
      failedCount++;
      
      // Cleanup temp doc if it failed mid-run
      if (tempFileId) {
        try {
          Drive.Files.remove(tempFileId);
        } catch (err) {}
      }
    }
  }
  
  var alertMsg = "Sync Completed!\n\n" +
                 "Successfully added: " + successCount + " new lead(s)\n" +
                 "Skipped (Duplicates): " + skippedCount + " lead(s)\n" +
                 "Failed: " + failedCount + " image(s)\n\n" +
                 "Processed images have been archived in the 'Processed/' subfolder.";
  
  if (failedCount > 0) {
    alertMsg += "\n\nFirst Encountered Error:\n" + firstError;
  }
  
  ui.alert(alertMsg);
}

/**
 * Text parsing algorithm mirroring the exact Python OCR field anchors and cleanups.
 */
function parseText(text) {
  // Split text into non-empty, stripped lines
  var lines = text.split('\n')
    .map(function(line) { return line.trim(); })
    .filter(function(line) { return line.length > 0; });
  
  var name = "";
  var dateTime = "";
  var phone = "";
  var email = "";
  var course = "";
  var qualification = "";
  var address = "";
  
  // 1. Date Time and Name parsing
  // Matches typical MM/DD/YY HH:MM AM/PM (supporting : and .)
  var datePattern = /\d{2}\/\d{2}\/\d{2,4}\s+\d{2}[:.]\d{2}\s*(?:AM|PM|am|pm)/i;
  var dateMatch = text.match(datePattern);
  if (dateMatch) {
    dateTime = dateMatch[0].trim();
    // Find the name as the line preceding the date timestamp
    for (var i = 0; i < lines.length; i++) {
      if (lines[i].indexOf(dateTime) !== -1) {
        if (i > 0) {
          name = lines[i - 1];
          break;
        }
      }
    }
  }
  
  // Fallback to "Lead details" anchor for Name and Date Time
  if (!name || !dateTime) {
    for (var i = 0; i < lines.length; i++) {
      if (lines[i].toLowerCase().indexOf("lead details") !== -1) {
        if (i + 1 < lines.length && !name) {
          name = lines[i + 1];
        }
        if (i + 2 < lines.length && !dateTime) {
          dateTime = lines[i + 2];
        }
        break;
      }
    }
  }
  
  // Post-processing name to avoid garbage fields
  if (name) {
    if (isLabel(name) || ["call", "email", "stage", "not contacted", ">"].indexOf(name.toLowerCase()) !== -1) {
      name = "";
    }
  }
  
  // 2. Field parsing using label triggers
  for (var i = 0; i < lines.length; i++) {
    var lineLower = lines[i].toLowerCase();
    
    // Phone
    if (lineLower.indexOf("phone number") !== -1 || lineLower.indexOf("phone") === 0) {
      var val = extractRestOfLine(lines[i], lineLower, ["phone number", "phone"]);
      if (val) {
        phone = val;
      } else if (i + 1 < lines.length) {
        var nextLine = lines[i + 1].trim();
        if (!isLabel(nextLine)) {
          phone = nextLine;
        }
      }
    }
    
    // Email
    if (lineLower.indexOf("email address") !== -1 || lineLower.indexOf("email") === 0) {
      var val = extractRestOfLine(lines[i], lineLower, ["email address", "email"]);
      if (val) {
        email = val;
      } else if (i + 1 < lines.length) {
        var nextLine = lines[i + 1].trim();
        if (!isLabel(nextLine)) {
          email = nextLine;
        }
      }
    }
    
    // Course
    if (lineLower.indexOf("course applying for") !== -1 || 
        lineLower.indexOf("which course") !== -1 || 
        lineLower.indexOf("course are you interested") !== -1) {
      var val = extractRestOfLine(lines[i], lineLower, ["course applying for", "which course are you interested in", "course are you interested in"]);
      if (val) {
        course = val;
      } else if (i + 1 < lines.length) {
        var nextLine = lines[i + 1].trim();
        if (!isLabel(nextLine)) {
          course = nextLine;
        }
      }
    }
    
    // Qualification
    if (lineLower.indexOf("what is your current qualification") !== -1 || 
        lineLower.indexOf("current qualification") !== -1 || 
        lineLower.indexOf("highest qualification") !== -1 ||
        lineLower.indexOf("qualification") === 0) {
      var val = extractRestOfLine(lines[i], lineLower, [
        "what is your current qualification", 
        "current qualification", 
        "highest qualification", 
        "qualification"
      ]);
      if (val) {
        qualification = val;
      } else if (i + 1 < lines.length) {
        var nextLine = lines[i + 1].trim();
        if (!isLabel(nextLine)) {
          qualification = nextLine;
        }
      }
    }
    
    // Address / City
    if (lineLower.indexOf("street address") !== -1 || 
        (lineLower.indexOf("address") !== -1 && lineLower.indexOf("email") === -1)) {
      var val = extractRestOfLine(lines[i], lineLower, ["street address", "address"]);
      if (val) {
        address = val;
      } else if (i + 1 < lines.length) {
        var nextLine = lines[i + 1].trim();
        if (!isLabel(nextLine)) {
          address = nextLine;
        }
      }
    } else if (lineLower === "city" || lineLower.indexOf("city") !== -1) {
      // Look at the line after first
      var foundCity = "";
      if (i + 1 < lines.length) {
        var nextLine = lines[i + 1].trim();
        if (nextLine && !isLabel(nextLine)) {
          foundCity = nextLine;
        }
      }
      // If not, look at the line before
      if (!foundCity && i - 1 >= 0) {
        var prevLine = lines[i - 1].trim();
        if (prevLine && !isLabel(prevLine) && prevLine !== qualification && prevLine !== course) {
          foundCity = prevLine;
        }
      }
      if (foundCity) {
        address = foundCity;
      }
    }
  }
  
  // 3. Post-processing Cleanups
  if (phone) {
    phone = phone.replace(/[^\d+]/g, "").trim(); // Keep only digits and '+'
    if (phone.indexOf("+") !== 0) {
      if (phone.length === 10) {
        phone = "+91" + phone;
      } else if (phone.length === 12 && phone.indexOf("91") === 0) {
        phone = "+" + phone;
      }
    }
  }
  
  if (email) {
    email = email.replace(/\s+/g, "");
    email = email.replace(/:/g, ".").replace(/;/g, ".");
    if (email.indexOf("@") === -1) {
      email = "";
    }
  }
  
  // Fallback search for Email anywhere in the text if we missed it
  if (!email) {
    for (var i = 0; i < lines.length; i++) {
      if (lines[i].indexOf("@") !== -1) {
        var cleaned = lines[i].replace(/\s+/g, "").replace(/:/g, ".").replace(/;/g, ".");
        if (cleaned.indexOf("@") !== -1) {
          email = cleaned;
          break;
        }
      }
    }
  }
  
  return {
    name: name.trim(),
    dateTime: dateTime.trim(),
    phone: phone.trim(),
    email: email.trim(),
    course: course.trim(),
    qualification: qualification.trim(),
    address: address.trim()
  };
}

/**
 * Checks if the text represents a known field label.
 */
function isLabel(text) {
  var textLower = text.toLowerCase();
  var labels = [
    "phone number",
    "email address",
    "which course are you interested in",
    "course are you interested in",
    "course applying for",
    "what is your current qualification",
    "current qualification",
    "highest qualification",
    "qualification",
    "street address",
    "address",
    "city",
    "username",
    "lead details",
    "request details",
    "contact info"
  ];
  for (var i = 0; i < labels.length; i++) {
    if (textLower === labels[i] || textLower.indexOf(labels[i]) === 0) {
      return true;
    }
  }
  return false;
}

/**
 * Helper to extract remaining text on same line after keyword matching.
 */
function extractRestOfLine(line, lineLower, keywords) {
  for (var i = 0; i < keywords.length; i++) {
    var kw = keywords[i];
    var idx = lineLower.indexOf(kw);
    if (idx !== -1) {
      var rest = line.substring(idx + kw.length).trim();
      // Remove leading separators like '?', ':', ';', '-', etc.
      rest = rest.replace(/^[?:;\-\s]+/, "").trim();
      return rest;
    }
  }
  return "";
}
