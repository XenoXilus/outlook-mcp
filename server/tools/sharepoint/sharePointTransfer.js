/**
 * SharePoint / OneDrive file transfer tools
 *
 * outlook_download_sharepoint_file – write a drive item's original bytes to a
 * local path. outlook_upload_sharepoint_file – send a local file to a drive
 * folder through a Graph upload session.
 *
 * Bytes never travel through the MCP response in either direction: a 15 MB
 * report is ~20 MB of base64, which no client can use.
 */

import fs from 'fs';
import path from 'path';
import { convertErrorToToolError, createValidationError, createToolError } from '../../utils/mcpErrorResponse.js';
import { createSafeResponse } from '../../utils/jsonUtils.js';
import { getWorkDirectory } from '../../utils/fileOutput.js';
import {
  getAllowedWriteDirs,
  getReceiptsDirectory,
  resolveDestination,
  sanitiseFilename,
  sha256Hex,
} from '../../utils/receiptFiles.js';

const MAX_DOWNLOAD = 250 * 1024 * 1024;
const MAX_UPLOAD = 250 * 1024 * 1024;
// Upload-session chunks must be a multiple of 320 KiB (Graph requirement). 10 × 320 KiB.
const UPLOAD_CHUNK_SIZE = 10 * 320 * 1024;

const ITEM_FIELDS = 'id,name,size,createdDateTime,lastModifiedDateTime,webUrl,file,folder,parentReference';
const ON_EXISTING = ['rename', 'overwrite', 'fail'];
const CONFLICT_BEHAVIOR = ['fail', 'replace', 'rename'];

function isGraphError(result) {
  return !!(result && result.isError !== undefined && result.content);
}

function isNotFound(result) {
  const details = (result && result._errorDetails) || {};
  return details.statusCode === 404 || /^(item)?NotFound$/i.test(String(details.code || ''));
}

function encodeSharingUrl(sharingUrl) {
  return Buffer.from(sharingUrl).toString('base64')
    .replace(/\+/g, '-')
    .replace(/\//g, '_')
    .replace(/=+$/, '');
}

/** Path of one drive item, or of the drive root when no item id is given. */
function itemPath(driveId, itemId) {
  const drive = `/drives/${encodeURIComponent(driveId)}`;
  return itemId ? `${drive}/items/${encodeURIComponent(itemId)}` : `${drive}/root`;
}

function nextFreePath(filePath) {
  const ext = path.extname(filePath);
  const base = ext ? filePath.slice(0, -ext.length) : filePath;
  for (let i = 2; ; i++) {
    const candidate = `${base} (${i})${ext}`;
    if (!fs.existsSync(candidate)) return candidate;
  }
}

/**
 * Local files may be uploaded only from the directories this server is
 * configured to work in, so a tool call can never send an arbitrary file
 * (keys, tokens, other projects) out to SharePoint.
 */
function assertUploadSource(localPath) {
  const resolved = path.resolve(localPath);
  const real = fs.realpathSync(resolved); // a symlink inside a root must not point outside it
  const roots = [getWorkDirectory(), getReceiptsDirectory(), ...getAllowedWriteDirs()]
    .map(root => {
      try { return fs.realpathSync(path.resolve(root)); } catch { return path.resolve(root); }
    });
  const contained = roots.some(root => real === root || real.startsWith(root + path.sep));
  if (!contained) {
    throw new Error(
      `localPath must be inside the work directory (${roots[0]}) or a directory listed in ` +
      `MCP_OUTLOOK_ALLOWED_WRITE_DIRS (${getAllowedWriteDirs().join(', ') || 'none configured'}), got: ${real}`
    );
  }
  return real;
}

/**
 * Download a SharePoint / OneDrive file to disk.
 * @param {object} authManager - Outlook authentication manager (same session)
 * @param {object} args - { driveId, fileId } or { sharePointUrl }, plus destDir, fileName, onExisting
 */
export async function downloadSharePointFileTool(authManager, args = {}) {
  try {
    const { sharePointUrl, fileId, destDir, fileName, onExisting = 'rename' } = args;
    let { driveId } = args;

    if (!sharePointUrl && !fileId) {
      return createValidationError('fileId', 'Either fileId (with driveId) or sharePointUrl is required');
    }
    if (fileId && !sharePointUrl && !driveId) {
      return createValidationError('driveId', 'driveId is required with fileId (use outlook_list_sharepoint_files to find both)');
    }
    if (!ON_EXISTING.includes(onExisting)) {
      return createValidationError('onExisting', `onExisting must be one of: ${ON_EXISTING.join(', ')}`);
    }

    await authManager.ensureAuthenticated();
    const graph = authManager.getGraphApiClient();

    // No @microsoft.graph.downloadUrl in $select: Graph does not always return it
    // (seen on SharePoint Online), and the /content endpoint below needs no URL.
    const item = sharePointUrl
      ? await graph.makeRequest(`/shares/u!${encodeSharingUrl(sharePointUrl)}/driveItem`, { select: ITEM_FIELDS })
      : await graph.makeRequest(itemPath(driveId, fileId), { select: ITEM_FIELDS });
    if (isGraphError(item)) return item;
    if (!item || !item.id) {
      return createToolError('SharePoint did not return the requested item', { code: 'NOT_FOUND', driveId, fileId, sharePointUrl });
    }
    if (item.folder) {
      return createValidationError('fileId', `"${item.name}" is a folder; only files can be downloaded`);
    }
    driveId = driveId || (item.parentReference && item.parentReference.driveId);
    if (!driveId) {
      return createToolError('Could not determine the drive of the shared file', { code: 'RESOLUTION_FAILED', sharePointUrl });
    }
    if (item.size > MAX_DOWNLOAD) {
      return createValidationError(
        'fileId',
        `"${item.name}" is ${Math.round(item.size / 1024 / 1024)} MB; the download limit is ${MAX_DOWNLOAD / 1024 / 1024} MB`
      );
    }

    // Containment is checked before any bytes are fetched.
    const destination = resolveDestination(destDir || getWorkDirectory(), fileName || item.name);
    let savedPath = destination.filePath;
    if (fs.existsSync(savedPath)) {
      if (onExisting === 'fail') {
        return createValidationError('onExisting', `${savedPath} already exists`);
      }
      if (onExisting === 'rename') savedPath = nextFreePath(savedPath);
    }

    const bytes = await graph.getBinary(`${itemPath(driveId, item.id)}/content`);
    if (isGraphError(bytes)) return bytes;
    if (!Buffer.isBuffer(bytes)) {
      return createToolError(`Download of "${item.name}" returned no content`, { code: 'DOWNLOAD_FAILED', driveId, fileId: item.id });
    }

    await fs.promises.mkdir(destination.dir, { recursive: true });
    const tempPath = `${savedPath}.part`;
    try {
      await fs.promises.writeFile(tempPath, bytes);
      await fs.promises.rename(tempPath, savedPath);
    } catch (writeError) {
      await fs.promises.rm(tempPath, { force: true });
      throw writeError;
    }

    return createSafeResponse({
      success: true,
      savedPath,
      bytes: bytes.length,
      sha256: sha256Hex(bytes),
      file: {
        id: item.id,
        driveId,
        name: item.name,
        size: item.size,
        mimeType: item.file && item.file.mimeType,
        lastModifiedDateTime: item.lastModifiedDateTime,
        webUrl: item.webUrl,
      },
      message: `Saved "${item.name}" (${bytes.length} bytes) to ${savedPath}`,
    });
  } catch (error) {
    if (error && error.isError) return error;
    return convertErrorToToolError(error, 'SharePoint file download failed');
  }
}

/**
 * Stream a local file to an upload session, chunk by chunk. Resolves to the
 * created driveItem, or to an MCP tool-error response.
 */
async function sendInChunks(uploadUrl, filePath, total, name, fetchImpl) {
  const handle = await fs.promises.open(filePath, 'r');
  try {
    const buffer = Buffer.allocUnsafe(Math.min(UPLOAD_CHUNK_SIZE, total));
    let start = 0;
    while (start < total) {
      const length = Math.min(UPLOAD_CHUNK_SIZE, total - start);
      const { bytesRead } = await handle.read(buffer, 0, length, start);
      if (bytesRead <= 0) {
        return createToolError(`Unexpected end of file reading ${name} at byte ${start}`, { code: 'UPLOAD_FAILED', name });
      }
      const end = start + bytesRead - 1;
      const chunk = bytesRead === buffer.length ? buffer : buffer.subarray(0, bytesRead);

      // The uploadUrl is pre-authenticated: no Authorization header.
      const response = await fetchImpl(uploadUrl, {
        method: 'PUT',
        headers: {
          'Content-Length': String(bytesRead),
          'Content-Range': `bytes ${start}-${end}/${total}`,
        },
        body: chunk,
      });

      if (response.status === 200 || response.status === 201) {
        return await response.json();
      }
      if (response.status !== 202) {
        let detail = '';
        try { detail = (await response.text()).slice(0, 500); } catch { /* body is optional */ }
        return createToolError(
          `Upload of ${name} failed at bytes ${start}-${end} of ${total}: HTTP ${response.status}` +
          (response.status === 409 ? ' (a file with this name already exists)' : ''),
          { code: response.status === 409 ? 'NAME_CONFLICT' : 'UPLOAD_FAILED', name, status: response.status, detail }
        );
      }
      start = end + 1;
    }
    return createToolError(`Upload of ${name} ended without a completion response`, { code: 'UPLOAD_FAILED', name });
  } finally {
    await handle.close();
  }
}

/**
 * Upload a local file into a SharePoint / OneDrive folder.
 * @param {object} authManager - Outlook authentication manager (same session)
 * @param {object} args - { localPath, driveId, parentItemId?, fileName?, conflictBehavior? }
 * @param {object} deps - { fetchImpl } for tests
 */
export async function uploadSharePointFileTool(authManager, args = {}, deps = {}) {
  try {
    const fetchImpl = deps.fetchImpl || fetch;
    const { localPath, driveId, parentItemId, fileName, conflictBehavior = 'fail' } = args;

    if (!localPath) return createValidationError('localPath', 'localPath (absolute path of the file to upload) is required');
    if (!path.isAbsolute(localPath)) return createValidationError('localPath', 'localPath must be an absolute path');
    if (!driveId) return createValidationError('driveId', 'driveId is required (use outlook_list_sharepoint_files to find it)');
    if (!CONFLICT_BEHAVIOR.includes(conflictBehavior)) {
      return createValidationError('conflictBehavior', `conflictBehavior must be one of: ${CONFLICT_BEHAVIOR.join(', ')}`);
    }

    let sourcePath, stat;
    try {
      sourcePath = assertUploadSource(localPath);
      stat = await fs.promises.stat(sourcePath);
    } catch (readError) {
      return createValidationError('localPath', readError.code === 'ENOENT' ? `Cannot read ${localPath}: no such file` : readError.message);
    }
    if (!stat.isFile()) return createValidationError('localPath', `${localPath} is not a regular file`);
    if (stat.size === 0) return createValidationError('localPath', `${localPath} is empty`);
    if (stat.size > MAX_UPLOAD) {
      return createValidationError('localPath', `${localPath} is ${Math.round(stat.size / 1024 / 1024)} MB; the upload limit is ${MAX_UPLOAD / 1024 / 1024} MB`);
    }

    const name = sanitiseFilename(fileName || path.basename(sourcePath));
    const target = `${itemPath(driveId, parentItemId)}:/${encodeURIComponent(name)}:`;

    await authManager.ensureAuthenticated();
    const graph = authManager.getGraphApiClient();

    // With 'fail', find a name clash before sending any bytes rather than after the last chunk.
    if (conflictBehavior === 'fail') {
      const existing = await graph.makeRequest(target, { select: 'id,name,webUrl' });
      if (isGraphError(existing)) {
        if (!isNotFound(existing)) return existing;
      } else if (existing && existing.id) {
        return createToolError(
          `"${name}" already exists in the target folder. Pass conflictBehavior "replace" to overwrite it or "rename" to keep both.`,
          { code: 'NAME_CONFLICT', existingItemId: existing.id, webUrl: existing.webUrl }
        );
      }
    }

    const session = await graph.postWithRetry(`${target}/createUploadSession`, {
      item: { '@microsoft.graph.conflictBehavior': conflictBehavior },
    });
    if (isGraphError(session)) return session;
    if (!session || !session.uploadUrl) {
      return createToolError(`Upload session for ${name} did not return an uploadUrl`, { code: 'UPLOAD_FAILED', name });
    }

    const uploaded = await sendInChunks(session.uploadUrl, sourcePath, stat.size, name, fetchImpl);
    if (isGraphError(uploaded)) return uploaded;

    return createSafeResponse({
      success: true,
      file: {
        id: uploaded.id,
        driveId: (uploaded.parentReference && uploaded.parentReference.driveId) || driveId,
        name: uploaded.name,
        size: uploaded.size,
        webUrl: uploaded.webUrl,
        lastModifiedDateTime: uploaded.lastModifiedDateTime,
      },
      uploadedFrom: sourcePath,
      bytes: stat.size,
      conflictBehavior,
      message: `Uploaded ${sourcePath} (${stat.size} bytes) as "${uploaded.name}"`,
    });
  } catch (error) {
    if (error && error.isError) return error;
    return convertErrorToToolError(error, 'SharePoint file upload failed');
  }
}
