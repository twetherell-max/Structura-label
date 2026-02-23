/**
 * Minimal Drive REST helper for files and folders so we can rely on the
 * https://www.googleapis.com/auth/drive.file scope instead of full Drive.
 */
const DriveService = {
  request_(method, endpoint, body) {
    const response = UrlFetchApp.fetch(`https://www.googleapis.com/drive/v3/${endpoint}`, {
      method,
      muteHttpExceptions: true,
      headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
      contentType: 'application/json',
      payload: body ? JSON.stringify(body) : null,
    });
    const code = response.getResponseCode();
    const content = response.getContentText();
    if (code >= 200 && code < 300) {
      return content ? JSON.parse(content) : null;
    } else {
      let errorMsg = content;
      try {
        const parsed = JSON.parse(content);
        if (parsed.error && parsed.error.message) {
          errorMsg = parsed.error.message;
        }
      } catch (e) {} // Not JSON
      throw new Error(errorMsg);
    }
  },

  getFileMetadata(fileId) {
    return this.request_('get', `files/${fileId}?fields=id,name,parents`, null);
  },

  patchFile(fileId, resource) {
    return this.request_('patch', `files/${fileId}?fields=id,name,parents`, resource);
  },

  removeParents(fileId, parentIds) {
    if (!parentIds || parentIds.length === 0) return;
    this.request_('patch', `files/${fileId}?removeParents=${parentIds.join(',')}`, { fields: 'id,parents' });
  },

  addParents(fileId, parentIds) {
    if (!parentIds || parentIds.length === 0) return;
    this.request_('patch', `files/${fileId}?addParents=${parentIds.join(',')}`, { fields: 'id,parents' });
  },
};
