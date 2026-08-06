/**
 * Gemini-Style Notepad Backend
 * Host this in Google Apps Script bound to a Google Spreadsheet.
 */

function doGet(e) {
  const template = HtmlService.createTemplateFromFile('index');
  // Inject the share parameter into the client-side environment if present
  template.shareId = (e && e.parameter && e.parameter.share) ? e.parameter.share : '';
  template.appUrl = ScriptApp.getService().getUrl();
  
  return template.evaluate()
      .setTitle('Gemini Notes')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Helper to get the spreadsheet and initialize sheets if they don't exist.
 */
function getDb() {
  let ss;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch (err) {
    // Suppress error
  }
  
  if (!ss) {
    // If not container-bound, look for a saved property or create a new spreadsheet
    const props = PropertiesService.getScriptProperties();
    let ssId = props.getProperty('SPREADSHEET_ID');
    if (!ssId) {
      const newSs = SpreadsheetApp.create('Gemini Notes Database');
      ssId = newSs.getId();
      props.setProperty('SPREADSHEET_ID', ssId);
    }
    ss = SpreadsheetApp.openById(ssId);
  }
  
  // Initialize Notes sheet if missing
  let notesSheet = ss.getSheetByName('Notes');
  if (!notesSheet) {
    notesSheet = ss.insertSheet('Notes');
    // Schema: ID, Title, Content (HTML), FolderID, UpdatedAt, Pinned, IsPublic
    notesSheet.appendRow(['ID', 'Title', 'Content', 'FolderID', 'UpdatedAt', 'Pinned', 'IsPublic']);
    notesSheet.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#f3f4f6');
    notesSheet.setFrozenRows(1);
  }
  
  // Initialize Folders sheet if missing
  let foldersSheet = ss.getSheetByName('Folders');
  if (!foldersSheet) {
    foldersSheet = ss.insertSheet('Folders');
    // Schema: FolderID, FolderName, CreatedAt
    foldersSheet.appendRow(['FolderID', 'FolderName', 'CreatedAt']);
    foldersSheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#f3f4f6');
    foldersSheet.setFrozenRows(1);
    
    // Add some default folders
    foldersSheet.appendRow(['work', 'Work 💼', new Date().toISOString()]);
    foldersSheet.appendRow(['personal', 'Personal 🏠', new Date().toISOString()]);
    foldersSheet.appendRow(['ideas', 'Ideas 💡', new Date().toISOString()]);
  }
  
  return ss;
}

/**
 * Returns all user data (Notes & Folders) for the owner view.
 */
function getInitialData() {
  try {
    const ss = getDb();
    
    // Load Folders
    const foldersSheet = ss.getSheetByName('Folders');
    const folderRows = foldersSheet.getDataRange().getValues();
    const folders = [];
    for (let i = 1; i < folderRows.length; i++) {
      folders.push({
        id: String(folderRows[i][0]),
        name: folderRows[i][1],
        createdAt: folderRows[i][2]
      });
    }
    
    // Load Notes
    const notesSheet = ss.getSheetByName('Notes');
    const noteRows = notesSheet.getDataRange().getValues();
    const notes = [];
    for (let i = 1; i < noteRows.length; i++) {
      notes.push({
        id: String(noteRows[i][0]),
        title: noteRows[i][1],
        content: noteRows[i][2],
        folderId: String(noteRows[i][3]),
        updatedAt: noteRows[i][4],
        pinned: noteRows[i][5] === true || noteRows[i][5] === 'TRUE',
        isPublic: noteRows[i][6] === true || noteRows[i][6] === 'TRUE'
      });
    }
    
    return {
      success: true,
      folders: folders,
      notes: notes
    };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Retrieves a single note if it is marked as public.
 */
function getSharedNote(shareId) {
  try {
    const ss = getDb();
    const sheet = ss.getSheetByName('Notes');
    const rows = sheet.getDataRange().getValues();
    
    for (let i = 1; i < rows.length; i++) {
      const id = String(rows[i][0]);
      const isPublic = rows[i][6] === true || rows[i][6] === 'TRUE';
      
      if (id === shareId) {
        if (isPublic) {
          return {
            success: true,
            note: {
              title: rows[i][1],
              content: rows[i][2],
              updatedAt: rows[i][4]
            }
          };
        } else {
          return { success: false, message: 'Note is private' };
        }
      }
    }
    return { success: false, message: 'Note not found' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Saves or updates a note in the sheet.
 */
function saveNote(note) {
  try {
    const ss = getDb();
    const sheet = ss.getSheetByName('Notes');
    const rows = sheet.getDataRange().getValues();
    
    let rowIndex = -1;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(note.id)) {
        rowIndex = i + 1;
        break;
      }
    }
    
    const timestamp = new Date().toISOString();
    
    if (rowIndex > -1) {
      // Update
      sheet.getRange(rowIndex, 2).setValue(note.title || 'Untitled Note');
      sheet.getRange(rowIndex, 3).setValue(note.content || '');
      sheet.getRange(rowIndex, 4).setValue(note.folderId || '');
      sheet.getRange(rowIndex, 5).setValue(timestamp);
      sheet.getRange(rowIndex, 6).setValue(note.pinned || false);
      sheet.getRange(rowIndex, 7).setValue(note.isPublic || false);
    } else {
      // Insert
      sheet.appendRow([
        note.id,
        note.title || 'Untitled Note',
        note.content || '',
        note.folderId || '',
        timestamp,
        note.pinned || false,
        note.isPublic || false
      ]);
    }
    
    return { success: true, updatedAt: timestamp };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Toggles the public share status of a note.
 */
function toggleShareNote(id, isPublic) {
  try {
    const ss = getDb();
    const sheet = ss.getSheetByName('Notes');
    const rows = sheet.getDataRange().getValues();
    
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        sheet.getRange(i + 1, 7).setValue(isPublic);
        return { success: true, isPublic: isPublic };
      }
    }
    return { success: false, message: 'Note not found' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Deletes a note.
 */
function deleteNote(id) {
  try {
    const ss = getDb();
    const sheet = ss.getSheetByName('Notes');
    const rows = sheet.getDataRange().getValues();
    
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        sheet.deleteRow(i + 1);
        return { success: true };
      }
    }
    return { success: false, message: 'Note not found' };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Creates or updates a folder.
 */
function saveFolder(folder) {
  try {
    const ss = getDb();
    const sheet = ss.getSheetByName('Folders');
    const rows = sheet.getDataRange().getValues();
    
    let rowIndex = -1;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(folder.id)) {
        rowIndex = i + 1;
        break;
      }
    }
    
    if (rowIndex > -1) {
      sheet.getRange(rowIndex, 2).setValue(folder.name);
    } else {
      sheet.appendRow([folder.id, folder.name, new Date().toISOString()]);
    }
    
    return { success: true };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Deletes a folder and moves its notes to 'no-folder'.
 */
function deleteFolder(folderId) {
  try {
    const ss = getDb();
    
    // Delete folder
    const foldersSheet = ss.getSheetByName('Folders');
    const folderRows = foldersSheet.getDataRange().getValues();
    for (let i = 1; i < folderRows.length; i++) {
      if (String(folderRows[i][0]) === String(folderId)) {
        foldersSheet.deleteRow(i + 1);
        break;
      }
    }
    
    // Update matching notes to clear folder ID
    const notesSheet = ss.getSheetByName('Notes');
    const noteRows = notesSheet.getDataRange().getValues();
    for (let i = 1; i < noteRows.length; i++) {
      if (String(noteRows[i][3]) === String(folderId)) {
        notesSheet.getRange(i + 1, 4).setValue('');
      }
    }
    
    return { success: true };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}
