import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';
import fs from 'fs';
import os from 'os';
import path from 'path';
import { getSharePointFileTool } from '../../tools/sharepoint/getSharePointFile.js';
import { mockGraphClient } from '../helpers/mockGraph.js';

// This tool wraps its payload: { savedToFile, content: { file } }
const fileOf = (res) => JSON.parse(res.content[0].text).content.file;

describe('getSharePointFileTool content download', () => {
  let workDir, savedWorkDir;

  beforeEach(() => {
    workDir = fs.mkdtempSync(path.join(os.tmpdir(), 'sp-get-'));
    savedWorkDir = process.env.MCP_OUTLOOK_WORK_DIR;
    process.env.MCP_OUTLOOK_WORK_DIR = workDir;
  });

  afterEach(() => {
    vi.unstubAllGlobals();
    if (savedWorkDir === undefined) delete process.env.MCP_OUTLOOK_WORK_DIR;
    else process.env.MCP_OUTLOOK_WORK_DIR = savedWorkDir;
    fs.rmSync(workDir, { recursive: true, force: true });
  });

  it('reads /content when Graph returns no downloadUrl instead of fetching undefined', async () => {
    const text = Buffer.from('plain notes');
    const { authManager, getBinary } = mockGraphClient(
      () => ({ id: 'item2', name: 'notes.txt', size: text.length, file: { mimeType: 'text/plain' } }),
      () => text
    );

    const file = fileOf(await getSharePointFileTool(authManager, { driveId: 'drive1', fileId: 'item2', downloadContent: true }));

    expect(getBinary).toHaveBeenCalledWith('/drives/drive1/items/item2/content');
    expect(file.contentError).toBeUndefined();
    expect(file.content).toBe('plain notes');
  });

  it('reads /content for a sharing link when Graph returns no downloadUrl', async () => {
    const text = Buffer.from('shared notes');
    const { authManager, makeRequest, getBinary } = mockGraphClient(
      () => ({ id: 'item3', name: 'shared.txt', size: text.length, file: { mimeType: 'text/plain' }, parentReference: { driveId: 'drive9' } }),
      () => text
    );

    const file = fileOf(await getSharePointFileTool(authManager, {
      sharePointUrl: 'https://contoso.sharepoint.com/:t:/g/IQAc4JStdWcl?e=abc',
      downloadContent: true,
    }));

    expect(makeRequest).toHaveBeenCalledTimes(1); // the item lookup only, no second request for the URL
    expect(getBinary).toHaveBeenCalledWith('/drives/drive9/items/item3/content');
    expect(file.contentError).toBeUndefined();
    expect(file.content).toBe('shared notes');
  });

  it('still uses the download URL when Graph returns one', async () => {
    const url = 'https://contoso.sharepoint.com/_layouts/15/download.aspx?UniqueId=abc&tempauth=x';
    const fetchMock = vi.fn(async () => ({
      ok: true,
      status: 200,
      statusText: 'OK',
      headers: { get: () => 'text/plain' },
      arrayBuffer: async () => new TextEncoder().encode('from url').buffer,
    }));
    vi.stubGlobal('fetch', fetchMock);
    const { authManager, getBinary } = mockGraphClient(
      () => ({ id: 'item4', name: 'url.txt', size: 8, file: { mimeType: 'text/plain' }, '@microsoft.graph.downloadUrl': url })
    );

    const file = fileOf(await getSharePointFileTool(authManager, { driveId: 'drive1', fileId: 'item4', downloadContent: true }));

    expect(fetchMock).toHaveBeenCalledWith(url);
    expect(getBinary).not.toHaveBeenCalled();
    expect(file.content).toBe('from url');
  });
});
