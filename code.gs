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
    const html = HtmlService.createTemplateFromFile('LabelManager')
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
  const folderId = labelData.folderId ? labelData.folderId.trim() : '';
  const emails = labelData.emails ? labelData.emails.trim() : '';

  if (!name) {
    throw new Error('Label name is required.');
  }
  if (!folderId) {
    throw new Error('Folder ID is required.');
  }

  const finalLabel = {
    name: name,
    folderId: folderId,
    emails: emails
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
  return { success: true, message: `Label "${labelName}" deleted.` };
}

/**
 * Creates a new folder in My Drive. Because this app creates it,
 * it will automatically have access to it even under the drive.file scope.
 * @param {string} folderName Name of the folder to create.
 * @returns {Object} Success status and folder ID.
 */
function createAppFolder(folderName) {
  try {
    const resource = {
      name: folderName,
      mimeType: 'application/vnd.google-apps.folder'
    };
    // Requires DriveService
