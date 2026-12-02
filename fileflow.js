// File to Matter: dedupe-then-upload orchestration (no DOM/Office, so it is unit-tested against a fake Graph).
import { duplicateCheck, safeFileName, isSensitiveAttachmentName, isBlockedFolderName } from './matter.js?v=1.3.3';

/**
 * graph: createGraph() client. matter: { id, driveId, name }. subfolderName: e.g. "Inspection".
 * files: [{ name, size?, getBytes: async () => Uint8Array, kind }]
 * Returns { folder, results: [{ name, status: 'saved'|'skipped'|'error', reason, webUrl }] }.
 */
export async function fileToMatter({ graph, matter, subfolderName, files, onProgress = () => {} }) {
  if (isBlockedFolderName(matter.name) || isBlockedFolderName(subfolderName)) throw new Error('Wire/bank folders are never used.');
  const folder = subfolderName
    ? await graph.ensureSubfolder(matter.driveId, matter.id, subfolderName)
    : { id: matter.id, name: matter.name, driveId: matter.driveId, created: false };
  const existing = (await graph.listFolderRaw(folder.driveId, folder.id)).filter((e) => !e.isFolder);
  const results = [];
  for (const f of files) {
    const name = safeFileName(f.name);
    if (isSensitiveAttachmentName(name)) { results.push({ name, status: 'skipped', reason: 'possible wire/bank/SSN document — never saved' }); continue; }
    onProgress(`Checking ${name}…`);
    // Cheap check first (name, and size when Outlook reported it), then again with the exact byte size.
    let dup = duplicateCheck(existing, { name, size: f.sizeExact ? f.size : 0 });
    if (dup.duplicate) { results.push({ name, status: 'skipped', reason: `duplicate (${dup.reason}: ${dup.match})` }); continue; }
    let bytes;
    try { bytes = await f.getBytes(); } catch (e) { results.push({ name, status: 'error', reason: e.message }); continue; }
    if (!bytes) { results.push({ name, status: 'skipped', reason: f.skipReason || 'no content' }); continue; }
    dup = duplicateCheck(existing, { name, size: bytes.length });
    if (dup.duplicate) { results.push({ name, status: 'skipped', reason: `duplicate (${dup.reason}: ${dup.match})` }); continue; }
    try {
      onProgress(`Saving ${name}…`);
      const item = await graph.uploadNew(folder.driveId, folder.id, name, bytes);
      existing.push({ name, size: bytes.length, isFolder: false });
      results.push({ name, status: 'saved', reason: '', webUrl: item?.webUrl || '' });
    } catch (e) {
      if (e.status === 409) { existing.push({ name, size: bytes.length }); results.push({ name, status: 'skipped', reason: 'duplicate (same name already in SharePoint)' }); }
      else results.push({ name, status: 'error', reason: e.message });
    }
  }
  return { folder, results };
}
