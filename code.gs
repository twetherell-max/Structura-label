/**
 * @OnlyCurrentDoc
 */

/**
 * Adds a custom menu to the Google Doc when opened.
 */
function onOpen(e) {
  DocumentApp.getUi()
      .createMenu('Label Manager')
      .addItem('Start', 'showLabelManager')
      .addToUi();
}

/**
 * Serves the LabelManager.html file to the user as a sidebar.
 */
function showLabelManager() {
  try {
    const html = HtmlService.createTemplateFromFile('Label Manager')
        .evaluate()
        .setTitle('Label Manager');
    DocumentApp.getUi().showSidebar(html);
  } catch (e) {
    Logger.log('Error showing Label Manager sidebar: ' + e.message);
    DocumentApp.getUi().alert('Error showing Label Manager sidebar: ' + e.message);
  }
}

/**
 * Retrieves the user's custom sharing labels from PropertiesService.
 * @returns {Array} An array of label objects.
 */
function getSharingLabels() {
  const userProperties = PropertiesService.getUserProperties();
  const saved = userProperties.getProperty('SHARING_LABELS');
  if (saved) {
    try {
      return JSON.parse(saved);
    } catch (e) {
      Logger.log("Error parsing saved sharing labels: " + e.message);
      return [];
    }
  }
  return [];
}

/**
 * Saves a custom sharing label (or updates an existing one) to PropertiesService.
 * @param {Object} labelData Data from the client-side form.
 * @returns {Object} A success response.
 */
function saveSharingLabel(labelData) {
  const name = labelData.name ? labelData.name.trim() : '';
  // Accept either a direct folderId or a folderLink (URL containing the ID)
  let folderId = labelData.folderId ? labelData.folderId.trim() : '';
  const folderLink = labelData.folderLink ? labelData.folderLink.trim() : '';
  if (!folderId && folderLink) {
    if (folderLink === 'root') {
      folderId = 'root';
    } else {
      const m = String(folderLink).match(/folders\/([a-zA-Z0-9_-]+)|drive\/folders\/([a-zA-Z0-9_-]+)/);
      if (m) folderId = m[1] || m[2] || '';
    }
  }
  const emails = labelData.emails ? labelData.emails.trim() : '';
  const fontFamily = labelData.fontFamily ? labelData.fontFamily.trim() : '';
  const fontSize = labelData.fontSize ? String(labelData.fontSize).trim() : '';

  if (!name) {
    throw new Error('Label name is required.');
  }
  if (!folderId) {
    throw new Error('Folder ID is required.');
  }

  const finalLabel = {
    name: name,
    folderId: folderId,
    folderLink: folderLink || '',
    emails: emails,
    fontFamily: fontFamily,
    fontSize: fontSize
  };

  const labels = getSharingLabels();
  const index = labels.findIndex(l => l.name === finalLabel.name);

  if (index > -1) {
    // Update existing label
    labels[index] = finalLabel;
  } else {
    // Add new label
    labels.push(finalLabel);
  }
  
  const userProperties = PropertiesService.getUserProperties();
  userProperties.setProperty('SHARING_LABELS', JSON.stringify(labels));
  return { success: true, message: `Label "${finalLabel.name}" saved successfully.` };
}

/**
 * Deletes a custom sharing label from the user's properties.
 * @param {string} labelName The name of the label to delete.
 * @returns {Object} A success response.
 */
function deleteSharingLabel(labelName) {
  let labels = getSharingLabels();
  const initialCount = labels.length;
  labels = labels.filter(l => l.name !== labelName);

  if (labels.length === initialCount) {
    throw new Error(`Label "${labelName}" not found.`);
  }

  const userProperties = PropertiesService.getUserProperties();
  userProperties.setProperty('SHARING_LABELS', JSON.stringify(labels));
    // Apply basic document formatting if provided on the label
    try {
      const formatAttrs = {};
      if (label.fontFamily) formatAttrs[DocumentApp.Attribute.FONT_FAMILY] = label.fontFamily;
      if (label.fontSize) {
        const size = Number(label.fontSize);
        if (!isNaN(size) && size > 0) formatAttrs[DocumentApp.Attribute.FONT_SIZE] = size;
      }
      if (Object.keys(formatAttrs).length) {
        const body = DocumentApp.getActiveDocument().getBody();
        body.setAttributes(formatAttrs);
      }
    } catch (e) {
      Logger.log('Error applying formatting from label: ' + e.message);
    }

    return { success: true, message: 'Sharing, placement and formatting applied.' };
}

/**
 * Creates a new folder in My Drive. Because this app creates it,
 * it will automatically have access to it even under the drive.file scope.
 * @param {string} folderName Name of the folder to create.
 * @returns {Object} Success status and folder ID.
 */
function createAppFolder(folderName) {
  try {
    const name = folderName && folderName.toString().trim() ? folderName.toString().trim() : 'Structura Folder';
    const resource = {
      name: name,
      mimeType: 'application/vnd.google-apps.folder'
    };
    // Use the lightweight Drive REST helper to create the folder.
    const created = DriveService.request_('post', 'files?fields=id,name', resource);
    if (created && created.id) {
      return { success: true, folderId: created.id, message: 'Folder created.' };
    }
    throw new Error('Unexpected response creating folder');

  } catch (e) {
    return { success: false, message: e && e.message ? e.message : String(e) };
  }
}

/**
 * Returns the script property value for the Google Picker API key.
 * Falls back to an empty string if not configured.
 */
function getPickerDeveloperKey() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty('GOOGLE_PICKER_API_KEY') || '';
}

/**
 * Returns the script property value for the Google Cloud project number used by Picker.
 */
function getProjectNumber() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty('GOOGLE_PROJECT_NUMBER') || '';
}

/**
 * Helper to set the Picker API key and project number into script properties.
 * Intended to be run from the Apps Script editor (or via clasp) by the developer.
 * @param {string} apiKey The API key for Google Picker.
 * @param {string=} projectNumber Optional numeric project number (App ID) for Picker.
 * @returns {Object} Success status.
 */
function setPickerProps(apiKey, projectNumber) {
  if (!apiKey || String(apiKey).trim() === '') {
    throw new Error('API key is required.');
  }
  const props = PropertiesService.getScriptProperties();
  props.setProperty('GOOGLE_PICKER_API_KEY', String(apiKey).trim());
  if (projectNumber && String(projectNumber).trim() !== '') {
    props.setProperty('GOOGLE_PROJECT_NUMBER', String(projectNumber).trim());
  }
  return { success: true, message: 'Picker properties set.' };
}

/**
 * Returns the OAuth token for the current user/session so client-side Picker can use it.
 */
function getOAuthToken() {
  return ScriptApp.getOAuthToken();
}

/**
 * Applies the sharing (adds editors) and moves the current document into the
 * configured folder for the given label name.
 * @param {string} labelName
 */
function updateDocumentSharingAndPlacement(labelName) {
  if (!labelName) throw new Error('Label name is required.');

  const labels = getSharingLabels();
  const label = labels.find(l => l.name === labelName);
  if (!label) throw new Error('Label "' + labelName + '" not found.');

  const doc = DocumentApp.getActiveDocument();
  if (!doc) throw new Error('No active document.');
  const docId = doc.getId();

  // Add editors if present
  if (label.emails) {
    const emails = label.emails.split(',').map(e => e.trim()).filter(Boolean);
    emails.forEach(function (email) {
      try {
        doc.addEditor(email);
      } catch (e) {
        // continue but report the error
        Logger.log('Failed adding editor ' + email + ': ' + e.message);
      }
    });
  }

  // Determine folderId: support either `folderId` or `folderLink` formats
  let folderId = null;
  if (label.folderId) folderId = label.folderId;
  if (!folderId && label.folderLink) {
    const m = String(label.folderLink).match(/folders\/([a-zA-Z0-9_-]+)|drive\/folders\/([a-zA-Z0-9_-]+)/);
    if (m) folderId = m[1] || m[2];
  }

  try {
    if (folderId && folderId !== 'root') {
      const meta = DriveService.getFileMetadata(docId);
      const parents = meta && meta.parents ? meta.parents : [];
      if (!parents.includes(folderId)) {
        // add new parent
        DriveService.addParents(docId, [folderId]);
        // remove old parents (except when empty)
        const toRemove = parents.filter(p => p !== folderId);
        if (toRemove.length) DriveService.removeParents(docId, toRemove);
      }
    }
  } catch (e) {
    Logger.log('Error moving document: ' + e.message);
    // don't fail the whole operation for placement issues
  }

  return { success: true, message: 'Sharing and placement applied.' };
}

/**
 * Optional entrypoint for Workspace Add-on CardService to open the sidebar.
 */
function showLabelManagerFromCard() {
  showLabelManager();
}
