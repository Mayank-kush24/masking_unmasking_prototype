const DATA_SHEET = "DATA_SHEET";
const ROLE_SHEET = "ROLE_REGISTRY";
const REQUEST_SHEET = "DEMASK_REQUESTS";
const LOG_SHEET = "AUDIT_LOGS";

/* ---------- MASKING ---------- */
function maskName(name) {
  if (!name || typeof name !== 'string') return "";
  return name[0] + "****";
}

function maskEmail(email) {
  if (!email || typeof email !== 'string') return "";
  const parts = email.split("@");
  if (parts.length !== 2) return email;
  const [u, d] = parts;
  if (u.length < 2) return email;
  return u.slice(0, 2) + "***@" + d;
}

function maskPhone(p) {
  if (!p) return "";
  const phoneStr = String(p).replace(/\D/g, '');
  if (phoneStr.length < 4) return phoneStr;
  return phoneStr.slice(0, 2) + "XXXXXX" + phoneStr.slice(-2);
}

/* ---------- ROW ACCESS TRACKING ---------- */
function getActiveRowAccess() {
  const props = PropertiesService.getScriptProperties();
  const accessData = props.getProperty("ROW_ACCESS_MAP");
  return accessData ? JSON.parse(accessData) : {};
}

function setActiveRowAccess(accessMap) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty("ROW_ACCESS_MAP", JSON.stringify(accessMap));
}

function addRowAccess(reqId, start, end, expiryTimestamp) {
  const accessMap = getActiveRowAccess();
  
  // For each row in the range, track this request
  for (let row = start; row <= end; row++) {
    if (!accessMap[row]) {
      accessMap[row] = [];
    }
    accessMap[row].push({
      reqId: reqId,
      expiryTimestamp: expiryTimestamp
    });
  }
  
  setActiveRowAccess(accessMap);
  Logger.log(`Added row access for ${reqId}: rows ${start}-${end} until ${new Date(expiryTimestamp)}`);
}

function removeRowAccess(reqId) {
  const accessMap = getActiveRowAccess();
  const rowsToRemask = [];
  
  // Remove this request from all rows and collect rows that need re-masking
  for (let row in accessMap) {
    const rowNum = parseInt(row);
    accessMap[row] = accessMap[row].filter(access => access.reqId !== reqId);
    
    // If no more active requests for this row, it needs re-masking
    if (accessMap[row].length === 0) {
      delete accessMap[row];
      rowsToRemask.push(rowNum);
    }
  }
  
  setActiveRowAccess(accessMap);
  Logger.log(`Removed row access for ${reqId}. Rows to re-mask: ${rowsToRemask.join(', ')}`);
  
  return rowsToRemask;
}

function getRowsStillActive() {
  const accessMap = getActiveRowAccess();
  const activeRows = new Set();
  
  for (let row in accessMap) {
    if (accessMap[row].length > 0) {
      activeRows.add(parseInt(row));
    }
  }
  
  return activeRows;
}

/* ---------- APPLY MASKING ---------- */
function applyMasking() {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(DATA_SHEET);
    
    if (!sh) {
      throw new Error(`Sheet "${DATA_SHEET}" not found`);
    }
    
    const data = sh.getDataRange().getValues();
    
    if (data.length <= 1) {
      Logger.log("No data rows to mask");
      return;
    }

    const nameValues = [];
    const emailValues = [];
    const phoneValues = [];
    const rows = [];
    
    for (let i = 1; i < data.length; i++) {
      rows.push(i + 1);
      nameValues.push([maskName(data[i][1])]);
      emailValues.push([maskEmail(data[i][3])]);
      phoneValues.push([maskPhone(data[i][5])]);
    }
    
    if (rows.length > 0) {
      const startRow = rows[0];
      const numRows = rows.length;
      
      // Temporarily remove protection for masked columns (B, D, F)
      const lastRow = sh.getLastRow();
      temporarilyRemoveProtectionForColumns(sh, [2, 4, 6]);
      
      try {
        sh.getRange(startRow, 2, numRows, 1).setValues(nameValues);
        sh.getRange(startRow, 4, numRows, 1).setValues(emailValues);
        sh.getRange(startRow, 6, numRows, 1).setValues(phoneValues);
      } finally {
        // Restore protection
        restoreProtection([], sh, lastRow);
      }
    }
    
    Logger.log(`Masked ${data.length - 1} rows`);
  } catch (e) {
    Logger.log(`Error in applyMasking: ${e.message}`);
    throw e;
  }
}

function onOpen() {
  try {
    const ui = SpreadsheetApp.getUi();
    const menu = ui.createMenu("UTS Controls");
    
    // Always show "Request Demask" for all users
    menu.addItem("Request Demask", "requestDemask");
    menu.addSeparator();
    
    // Only show admin functions for editors
    try {
      if (isUserEditor()) {
        menu.addSubMenu(
          ui.createMenu("Approvals")
            .addItem("Approve Pending Request", "approveRequest")
        );
        menu.addSeparator();
        menu.addItem("Apply Masking", "applyMasking");
        menu.addSeparator();
        menu.addSubMenu(
          ui.createMenu("Protection")
            .addItem("Setup Data Protection", "setupDataProtection")
            .addItem("Remove Protection", "removeDataProtection")
        );
      }
    } catch (e) {
      // If permission check fails, still show the menu with request option
      Logger.log(`Error checking user permissions in onOpen: ${e.message}`);
    }
    
    menu.addToUi();
    
    // Automatically setup protection on open (only for editors, silently fail for others)
    try {
      if (isUserEditor()) {
        setupDataProtection();
      }
    } catch (e) {
      // Silently fail - protection setup is not critical for menu display
      Logger.log(`Error in setupDataProtection during onOpen: ${e.message}`);
    }
  } catch (e) {
    Logger.log(`Error in onOpen: ${e.message}`);
  }
}

/* ---------- DATA PROTECTION ---------- */
function isUserEditor() {
  try {
    const ss = SpreadsheetApp.getActive();
    const userEmail = Session.getActiveUser().getEmail();
    
    // Check if user has edit access
    const permissions = ss.getEditors();
    return permissions.some(editor => editor.getEmail() === userEmail) || 
           ss.getOwner().getEmail() === userEmail;
  } catch (e) {
    Logger.log(`Error checking user permissions: ${e.message}`);
    return false;
  }
}

function setupDataProtection() {
  try {
    const ss = SpreadsheetApp.getActive();
    const dataSh = ss.getSheetByName(DATA_SHEET);
    
    if (!dataSh) {
      Logger.log(`Sheet "${DATA_SHEET}" not found`);
      return;
    }
    
    // Remove existing protections on this sheet
    const existingProtections = dataSh.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    existingProtections.forEach(protection => {
      if (protection.getDescription().includes("PII Protection")) {
        protection.remove();
      }
    });
    
    const lastRow = dataSh.getLastRow();
    if (lastRow <= 1) {
      Logger.log("No data rows to protect");
      return;
    }
    
    // Protect all data columns (A, B, C, D, E, F) - both original and masked data
    // System functions will temporarily remove protection when needed
    
    // Column A: Original names
    if (lastRow > 1) {
      const nameRange = dataSh.getRange(2, 1, lastRow - 1, 1);
      const nameProtection = nameRange.protect().setDescription("PII Protection - Names Original");
      const nameEditors = nameProtection.getEditors();
      nameEditors.forEach(editor => {
        if (editor.getEmail() !== ss.getOwner().getEmail()) {
          nameProtection.removeEditor(editor);
        }
      });
      nameProtection.setWarningOnly(false);
    }
    
    // Column B: Masked names
    if (lastRow > 1) {
      const maskedNameRange = dataSh.getRange(2, 2, lastRow - 1, 1);
      const maskedNameProtection = maskedNameRange.protect().setDescription("PII Protection - Names Masked");
      const maskedNameEditors = maskedNameProtection.getEditors();
      maskedNameEditors.forEach(editor => {
        if (editor.getEmail() !== ss.getOwner().getEmail()) {
          maskedNameProtection.removeEditor(editor);
        }
      });
      maskedNameProtection.setWarningOnly(false);
    }
    
    // Column C: Original emails
    if (lastRow > 1) {
      const emailRange = dataSh.getRange(2, 3, lastRow - 1, 1);
      const emailProtection = emailRange.protect().setDescription("PII Protection - Emails Original");
      const emailEditors = emailProtection.getEditors();
      emailEditors.forEach(editor => {
        if (editor.getEmail() !== ss.getOwner().getEmail()) {
          emailProtection.removeEditor(editor);
        }
      });
      emailProtection.setWarningOnly(false);
    }
    
    // Column D: Masked emails
    if (lastRow > 1) {
      const maskedEmailRange = dataSh.getRange(2, 4, lastRow - 1, 1);
      const maskedEmailProtection = maskedEmailRange.protect().setDescription("PII Protection - Emails Masked");
      const maskedEmailEditors = maskedEmailProtection.getEditors();
      maskedEmailEditors.forEach(editor => {
        if (editor.getEmail() !== ss.getOwner().getEmail()) {
          maskedEmailProtection.removeEditor(editor);
        }
      });
      maskedEmailProtection.setWarningOnly(false);
    }
    
    // Column E: Original phones
    if (lastRow > 1) {
      const phoneRange = dataSh.getRange(2, 5, lastRow - 1, 1);
      const phoneProtection = phoneRange.protect().setDescription("PII Protection - Phones Original");
      const phoneEditors = phoneProtection.getEditors();
      phoneEditors.forEach(editor => {
        if (editor.getEmail() !== ss.getOwner().getEmail()) {
          phoneProtection.removeEditor(editor);
        }
      });
      phoneProtection.setWarningOnly(false);
    }
    
    // Column F: Masked phones
    if (lastRow > 1) {
      const maskedPhoneRange = dataSh.getRange(2, 6, lastRow - 1, 1);
      const maskedPhoneProtection = maskedPhoneRange.protect().setDescription("PII Protection - Phones Masked");
      const maskedPhoneEditors = maskedPhoneProtection.getEditors();
      maskedPhoneEditors.forEach(editor => {
        if (editor.getEmail() !== ss.getOwner().getEmail()) {
          maskedPhoneProtection.removeEditor(editor);
        }
      });
      maskedPhoneProtection.setWarningOnly(false);
    }
    
    // Note: Google Sheets protection prevents editing but cannot fully prevent
    // copying for viewers (browser limitation). However, it makes it harder
    // and we log all edit attempts via onEdit trigger.
    
    Logger.log("Data protection setup completed");
    logAction(Session.getActiveUser().getEmail(), "PROTECTION_SETUP", "Data protection enabled");
    
  } catch (e) {
    Logger.log(`Error in setupDataProtection: ${e.message}`);
    throw e;
  }
}

function removeDataProtection() {
  try {
    const ss = SpreadsheetApp.getActive();
    const dataSh = ss.getSheetByName(DATA_SHEET);
    
    if (!dataSh) {
      Logger.log(`Sheet "${DATA_SHEET}" not found`);
      return;
    }
    
    // Check if user is editor
    if (!isUserEditor()) {
      SpreadsheetApp.getUi().alert("Error", "Only editors can remove protection", SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    
    // Remove all protections
    const protections = dataSh.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    protections.forEach(protection => {
      if (protection.getDescription().includes("PII Protection")) {
        protection.remove();
      }
    });
    
    Logger.log("Data protection removed");
    logAction(Session.getActiveUser().getEmail(), "PROTECTION_REMOVED", "Data protection disabled");
    SpreadsheetApp.getUi().alert("Success", "Protection removed successfully", SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (e) {
    Logger.log(`Error in removeDataProtection: ${e.message}`);
    SpreadsheetApp.getUi().alert("Error", `Failed to remove protection: ${e.message}`, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

// Helper function to temporarily remove protection for system operations
function temporarilyRemoveProtectionForColumns(dataSh, columns) {
  const removedProtections = [];
  const protections = dataSh.getProtections(SpreadsheetApp.ProtectionType.RANGE);
  
  protections.forEach(protection => {
    if (protection.getDescription().includes("PII Protection")) {
      const range = protection.getRange();
      const startCol = range.getColumn();
      if (columns.includes(startCol)) {
        removedProtections.push(protection);
        protection.remove();
      }
    }
  });
  
  return removedProtections;
}

// Helper function to restore protection after system operations
function restoreProtection(removedProtections, dataSh, lastRow) {
  // Protection will be restored by setupDataProtection
  // This function is kept for future use if needed
  setupDataProtection();
}

// Helper function to ensure REQUEST_SHEET is accessible for viewers
function ensureRequestSheetAccessible(sheet) {
  try {
    // Remove any protections on REQUEST_SHEET to allow viewers to submit requests
    const protections = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    protections.forEach(protection => {
      if (protection.getDescription().includes("PII Protection")) {
        protection.remove();
      }
    });
    
    // Also check sheet-level protection
    const sheetProtections = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    sheetProtections.forEach(protection => {
      if (protection.getDescription().includes("PII Protection")) {
        protection.remove();
      }
    });
  } catch (e) {
    Logger.log(`Error ensuring REQUEST_SHEET accessibility: ${e.message}`);
  }
}

function onEdit(e) {
  try {
    const sheet = e.source.getActiveSheet();
    const range = e.range;
    const user = Session.getActiveUser().getEmail();
    
    // Only monitor the DATA_SHEET
    if (sheet.getName() !== DATA_SHEET) {
      return;
    }
    
    // Check if editing protected columns (A-F: all data columns) without editor access
    const col = range.getColumn();
    const row = range.getRow();
    
    // Skip header row
    if (row === 1) {
      return;
    }
    
    // If editing any protected data column (A, B, C, D, E, F) and user is not an editor
    if ((col >= 1 && col <= 6) && !isUserEditor()) {
      // Log unauthorized edit attempt
      logAction(user, "UNAUTHORIZED_EDIT_ATTEMPT", `Column ${col}, Row ${row}`);
      Logger.log(`Unauthorized edit attempt by ${user} on column ${col}, row ${row}`);
    }
    
  } catch (e) {
    Logger.log(`Error in onEdit: ${e.message}`);
  }
}

function requestDemask() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    const rowsResponse = ui.prompt(
      "Request Demask", 
      "Enter row numbers (e.g. 2-4 or single row like 5):",
      ui.ButtonSet.OK_CANCEL
    );
    
    if (rowsResponse.getSelectedButton() !== ui.Button.OK) {
      return;
    }
    
    const rowsInput = rowsResponse.getResponseText().trim();
    if (!rowsInput) {
      ui.alert("Error", "Row numbers cannot be empty", ui.ButtonSet.OK);
      return;
    }
    
    if (!validateRowFormat(rowsInput)) {
      ui.alert("Error", "Invalid format. Use: 2-4 or 5", ui.ButtonSet.OK);
      return;
    }
    
    const hoursResponse = ui.prompt(
      "Access Duration",
      "Access duration in hours (0.01-72, decimals allowed):",
      ui.ButtonSet.OK_CANCEL
    );
    
    if (hoursResponse.getSelectedButton() !== ui.Button.OK) {
      return;
    }
    
    const hours = Number(hoursResponse.getResponseText());
    if (isNaN(hours) || hours < 0.01 || hours > 72) {
      ui.alert("Error", "Hours must be between 0.01 and 72 (decimals allowed)", ui.ButtonSet.OK);
      return;
    }
    
    const reasonResponse = ui.prompt(
      "Reason for Demasking",
      "Please provide a reason for requesting access to unmasked data:",
      ui.ButtonSet.OK_CANCEL
    );
    
    if (reasonResponse.getSelectedButton() !== ui.Button.OK) {
      return;
    }
    
    const reason = reasonResponse.getResponseText().trim();
    if (!reason) {
      ui.alert("Error", "Reason cannot be empty", ui.ButtonSet.OK);
      return;
    }

    const user = Session.getActiveUser().getEmail();
    if (!user) {
      ui.alert("Error", "Unable to identify user", ui.ButtonSet.OK);
      return;
    }
    
    const ss = SpreadsheetApp.getActive();
    const sheet = ss.getSheetByName(REQUEST_SHEET);
    
    if (!sheet) {
      throw new Error(`Sheet "${REQUEST_SHEET}" not found`);
    }

    const id = "REQ_" + Date.now();
    const timestamp = new Date();

    // Ensure REQUEST_SHEET is accessible (not protected)
    ensureRequestSheetAccessible(sheet);
    
    try {
      // Use getRange().setValues() instead of appendRow() for better permission handling
      const lastRow = sheet.getLastRow();
      const nextRow = lastRow + 1;
      
      sheet.getRange(nextRow, 1, 1, 8).setValues([[
        id,
        user,
        rowsInput,
        "phone,email,name",
        hours,
        "PENDING",
        timestamp,
        reason
      ]]);
      
      logAction(user, "REQUEST_DEMASK", rowsInput);
      
      ui.alert(
        "Success", 
        `Request ${id} submitted for rows ${rowsInput}`, 
        ui.ButtonSet.OK
      );
    } catch (appendError) {
      // If user doesn't have edit permissions, provide helpful message
      const errorMsg = appendError.toString().toLowerCase();
      if (errorMsg.includes("permission") || errorMsg.includes("access") || errorMsg.includes("protected")) {
        ui.alert(
          "Permission Required", 
          "To submit demask requests, you need 'Editor' access to this spreadsheet.\n\n" +
          "Note: Your access to sensitive data will still be restricted - you can only submit requests, not view or edit the actual data.\n\n" +
          "Please contact the spreadsheet owner to grant you Editor access.", 
          ui.ButtonSet.OK
        );
        Logger.log(`Permission error for user ${user}: ${appendError.message}`);
        return;
      } else {
        throw appendError;
      }
    }
    
  } catch (e) {
    ui.alert("Error", `Failed to submit request: ${e.message}`, ui.ButtonSet.OK);
    Logger.log(`Error in requestDemask: ${e.message}`);
  }
}

function validateRowFormat(input) {
  return /^\d+(-\d+)?$/.test(input);
}

function approveRequest() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    const ss = SpreadsheetApp.getActive();
    const reqSh = ss.getSheetByName(REQUEST_SHEET);
    const dataSh = ss.getSheetByName(DATA_SHEET);

    if (!reqSh || !dataSh) {
      throw new Error("Required sheets not found");
    }

    const reqs = reqSh.getDataRange().getValues();
    const reqsDisplay = reqSh.getDataRange().getDisplayValues();
    let approved = false;

    for (let i = 1; i < reqs.length; i++) {
      if (reqs[i][5] === "PENDING") {
        const reqId = reqs[i][0];
        const requester = reqs[i][1];
        const rowsInput = String(reqsDisplay[i][2] || reqs[i][2]).trim();
        const hours = Number(reqs[i][4]);
        
        const parts = rowsInput.split("-");
        
        let start, end;
        if (parts.length === 1) {
          start = end = Number(parts[0]);
        } else {
          start = Number(parts[0]);
          end = Number(parts[1]);
        }
        
        if (isNaN(start) || isNaN(end) || start > end || start < 2) {
          Logger.log(`Invalid row range: ${rowsInput}`);
          continue;
        }
        
        const maxRow = dataSh.getLastRow();
        if (start > maxRow || end > maxRow) {
          Logger.log(`Row range ${rowsInput} exceeds data range`);
          continue;
        }

        // Unmask the data - batch operation
        const numRows = end - start + 1;
        if (numRows > 0) {
          // Temporarily remove protection for masked columns (B, D, F)
          const lastRow = dataSh.getLastRow();
          temporarilyRemoveProtectionForColumns(dataSh, [2, 4, 6]);
          
          try {
            const originalNames = dataSh.getRange(start, 1, numRows, 1).getValues();
            const originalEmails = dataSh.getRange(start, 3, numRows, 1).getValues();
            const originalPhones = dataSh.getRange(start, 5, numRows, 1).getValues();
            
            dataSh.getRange(start, 2, numRows, 1).setValues(originalNames);
            dataSh.getRange(start, 4, numRows, 1).setValues(originalEmails);
            dataSh.getRange(start, 6, numRows, 1).setValues(originalPhones);
          } finally {
            // Restore protection
            restoreProtection([], dataSh, lastRow);
          }
        }
        
        reqSh.getRange(i + 1, 6).setValue("APPROVED");
        reqSh.getRange(i + 1, 9).setValue(new Date());
        
        // Schedule expiry and track row access
        const expiryTimestamp = Date.now() + (hours * 60 * 60 * 1000);
        scheduleExpiry(reqId, start, end, hours, expiryTimestamp);
        addRowAccess(reqId, start, end, expiryTimestamp);
        
        logAction(requester, "DEMASK_APPROVED", rowsInput);
        
        approved = true;
        
        ui.alert(
          "Approved", 
          `Request ${reqId} approved. Rows ${rowsInput} unmasked for ${hours} hours.`,
          ui.ButtonSet.OK
        );
        break;
      }
    }
    
    if (!approved) {
      ui.alert("Info", "No pending requests found", ui.ButtonSet.OK);
    }
    
  } catch (e) {
    ui.alert("Error", `Failed to approve request: ${e.message}`, ui.ButtonSet.OK);
    Logger.log(`Error in approveRequest: ${e.message}`);
  }
}

function scheduleExpiry(reqId, start, end, hours, expiryTimestamp) {
  try {
    const trigger = ScriptApp.newTrigger("expireDemask")
      .timeBased()
      .after(hours * 60 * 60 * 1000)
      .create();
    
    const triggerId = trigger.getUniqueId();
    const expiryData = {
      reqId: reqId,
      start: start,
      end: end,
      timestamp: Date.now(),
      expiryTimestamp: expiryTimestamp,
      hours: hours,
      triggerId: triggerId
    };
    
    const props = PropertiesService.getScriptProperties();
    props.setProperty(reqId, JSON.stringify(expiryData));
    props.setProperty("TRIGGER_" + triggerId, reqId);
      
    Logger.log(`Scheduled expiry for ${reqId} at ${new Date(expiryTimestamp)} (in ${hours} hours)`);
  } catch (e) {
    Logger.log(`Error in scheduleExpiry: ${e.message}`);
    throw e;
  }
}

function expireDemask(e) {
  try {
    const ss = SpreadsheetApp.getActive();
    const dataSh = ss.getSheetByName(DATA_SHEET);
    const reqSh = ss.getSheetByName(REQUEST_SHEET);
    
    if (!dataSh) {
      throw new Error(`Sheet "${DATA_SHEET}" not found`);
    }

    const props = PropertiesService.getScriptProperties();
    const now = Date.now();
    
    // Find which request triggered this call
    let reqIdToExpire = null;
    let reqData = null;
    
    // If trigger event object is available, use it
    if (e && e.triggerUid) {
      const triggerId = e.triggerUid;
      reqIdToExpire = props.getProperty("TRIGGER_" + triggerId);
      Logger.log(`Trigger ${triggerId} fired for request ${reqIdToExpire}`);
    }
    
    // If we couldn't identify from trigger, find the most recently expired request
    if (!reqIdToExpire) {
      const allProps = props.getProperties();
      let closestReq = null;
      let smallestDiff = Infinity;
      
      for (let key in allProps) {
        if (!key.startsWith("REQ_")) continue;
        
        try {
          const data = JSON.parse(allProps[key]);
          const timeDiff = now - data.expiryTimestamp;
          
          // Find requests that have expired (within last 5 minutes to be safe)
          if (timeDiff >= 0 && timeDiff < 300000 && timeDiff < smallestDiff) {
            smallestDiff = timeDiff;
            closestReq = { reqId: key, data: data };
          }
        } catch (err) {
          Logger.log(`Error parsing ${key}: ${err.message}`);
        }
      }
      
      if (closestReq) {
        reqIdToExpire = closestReq.reqId;
        reqData = closestReq.data;
        Logger.log(`Found expired request ${reqIdToExpire} (expired ${smallestDiff}ms ago)`);
      }
    }
    
    if (!reqIdToExpire) {
      Logger.log("No expired request found to process");
      return;
    }
    
    // Load request data if not already loaded
    if (!reqData) {
      const dataStr = props.getProperty(reqIdToExpire);
      if (!dataStr) {
        Logger.log(`Request ${reqIdToExpire} not found in properties`);
        return;
      }
      reqData = JSON.parse(dataStr);
    }
    
    const { start, end, triggerId } = reqData;
    
    Logger.log(`Processing expiry for ${reqIdToExpire}: rows ${start}-${end}`);
    
    // Remove this request from row access tracking and get rows that need re-masking
    const rowsToRemask = removeRowAccess(reqIdToExpire);
    
    if (rowsToRemask.length > 0) {
      // Sort rows for efficient batching
      rowsToRemask.sort((a, b) => a - b);
      
      // Group consecutive rows for batch operations
      const groups = [];
      let currentGroup = [rowsToRemask[0]];
      
      for (let i = 1; i < rowsToRemask.length; i++) {
        if (rowsToRemask[i] === rowsToRemask[i-1] + 1) {
          currentGroup.push(rowsToRemask[i]);
        } else {
          groups.push(currentGroup);
          currentGroup = [rowsToRemask[i]];
        }
      }
      groups.push(currentGroup);
      
      // Temporarily remove protection for masked columns (B, D, F)
      const lastRow = dataSh.getLastRow();
      temporarilyRemoveProtectionForColumns(dataSh, [2, 4, 6]);
      
      try {
        // Re-mask each group of consecutive rows
        for (let group of groups) {
          const groupStart = group[0];
          const groupEnd = group[group.length - 1];
          const numRows = groupEnd - groupStart + 1;
          
          const originalNames = dataSh.getRange(groupStart, 1, numRows, 1).getValues();
          const originalEmails = dataSh.getRange(groupStart, 3, numRows, 1).getValues();
          const originalPhones = dataSh.getRange(groupStart, 5, numRows, 1).getValues();
          
          const maskedNames = originalNames.map(row => [maskName(row[0])]);
          const maskedEmails = originalEmails.map(row => [maskEmail(row[0])]);
          const maskedPhones = originalPhones.map(row => [maskPhone(row[0])]);
          
          dataSh.getRange(groupStart, 2, numRows, 1).setValues(maskedNames);
          dataSh.getRange(groupStart, 4, numRows, 1).setValues(maskedEmails);
          dataSh.getRange(groupStart, 6, numRows, 1).setValues(maskedPhones);
          
          Logger.log(`Re-masked rows ${groupStart}-${groupEnd}`);
        }
      } finally {
        // Restore protection
        restoreProtection([], dataSh, lastRow);
      }
      
      logAction("SYSTEM", "DEMASK_EXPIRED", `Re-masked rows: ${rowsToRemask.join(', ')}`);
    } else {
      Logger.log(`No rows to re-mask - rows ${start}-${end} still have active requests`);
      logAction("SYSTEM", "DEMASK_EXPIRED_SKIP", `Rows ${start}-${end} still active for other requests`);
    }
    
    // Update request status to EXPIRED
    if (reqSh) {
      const reqs = reqSh.getDataRange().getValues();
      for (let i = 1; i < reqs.length; i++) {
        if (reqs[i][0] === reqIdToExpire) {
          reqSh.getRange(i + 1, 6).setValue("EXPIRED");
          reqSh.getRange(i + 1, 10).setValue(new Date());
          break;
        }
      }
    }
    
    // Clean up trigger and properties
    if (triggerId) {
      try {
        const triggers = ScriptApp.getProjectTriggers();
        triggers.forEach(trigger => {
          if (trigger.getUniqueId() === triggerId) {
            ScriptApp.deleteTrigger(trigger);
            Logger.log(`Deleted trigger ${triggerId}`);
          }
        });
        props.deleteProperty("TRIGGER_" + triggerId);
      } catch (err) {
        Logger.log(`Error cleaning trigger: ${err.message}`);
      }
    }
    
    props.deleteProperty(reqIdToExpire);
    Logger.log(`Successfully processed expiry for ${reqIdToExpire}`);
    
  } catch (e) {
    Logger.log(`Error in expireDemask: ${e.message}`);
    Logger.log(e.stack);
  }
}

function logAction(user, action, details) {
  try {
    const ss = SpreadsheetApp.getActive();
    const logSh = ss.getSheetByName(LOG_SHEET);
    
    if (!logSh) {
      throw new Error(`Sheet "${LOG_SHEET}" not found`);
    }
    
    logSh.appendRow([
      new Date(), 
      user, 
      action, 
      String(details)
    ]);
  } catch (e) {
    Logger.log(`Error in logAction: ${e.message}`);
  }
}

/* ---------- DEBUG/ADMIN FUNCTIONS ---------- */
function debugRowAccess() {
  const accessMap = getActiveRowAccess();
  Logger.log("Current active row access:");
  Logger.log(JSON.stringify(accessMap, null, 2));
}

function clearAllRowAccess() {
  PropertiesService.getScriptProperties().deleteProperty("ROW_ACCESS_MAP");
  Logger.log("Cleared all row access tracking");
}