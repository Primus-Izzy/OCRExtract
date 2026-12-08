// Fake Google Drive OCR for the OCRExtract tests. The mock runtime's Drive advanced service is a
// permissive recorder and its DocumentApp keeps no content, so the tests replace both globals:
// Drive.Files.create (v3) or Drive.Files.insert (v2) records the conversion request (resource,
// uploaded blob, options) and registers the temporary Google Doc in the mock's DriveApp (so that
// DriveApp.getFileById(id).setTrashed(true) works like in Apps Script), and DocumentApp.openById
// returns the "recognized" text configured for the uploaded file name. DocumentApp is built with
// the mock's typed API model, so non-existent methods still fail.

/**
 * @param rt       gas-mock runtime
 * @param texts    { [uploadedFileName]: recognizedText } or a function (createdFile) => text
 * @param options  { version: 'v3' (default) | 'v2' }
 * @return calls   { created, trashed, opened, failCreate, failOpen } (set fail* to a message to make
 *                 the next calls throw); `trashed` lists the temporary documents that are in the trash
 */
export function installFakeOcr(rt, texts = {}, options = {}) {
  const calls = { created: [], opened: [], failCreate: null, failOpen: null };
  Object.defineProperty(calls, 'trashed', {
    get: () => calls.created.filter(c => rt.eval(`DriveApp.getFileById(${JSON.stringify(c.id)}).isTrashed()`)).map(c => ({ id: c.id, trashed: true })),
  });
  const convert = (resource, blob, opts) => {
    if (calls.failCreate) throw new rt.env.realm.Error(calls.failCreate);
    const id = `ocr-doc-${calls.created.length + 1}`;
    const name = resource.name ?? resource.title;
    calls.created.push({ id, name, mimeType: resource.mimeType, blobType: blob.getContentType(), blobName: blob.getName(), bytes: blob.getBytes().length, options: { ...opts } });
    rt.env.registerDriveFile({ id, name, mimeType: resource.mimeType });
    return { id, name, mimeType: resource.mimeType };
  };
  rt.context.Drive = { Files: options.version === 'v2' ? { insert: convert } : { create: convert } };
  rt.context.DocumentApp = rt.env.typed('Document.DocumentApp', {
    openById: id => {
      calls.opened.push(id);
      const file = calls.created.find(c => c.id === id);
      if (calls.failOpen) throw new rt.env.realm.Error(calls.failOpen);
      const text = typeof texts === 'function' ? texts(file) : texts[file.blobName] ?? '';
      return rt.env.typed('Document.Document', { getBody: () => rt.env.typed('Document.Body', { getText: () => text }) });
    },
  });
  return calls;
}
