import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';
import fs from 'fs';
import os from 'os';
import path from 'path';
import crypto from 'crypto';
import { downloadSharePointFileTool, uploadSharePointFileTool } from '../../tools/sharepoint/sharePointTransfer.js';
import { mockGraphClient, mockGraphErrorResult } from '../helpers/mockGraph.js';

const DOCX_BYTES = Buffer.concat([Buffer.from('PK\x03\x04'), crypto.randomBytes(2048)]);
const ITEM = {
  id: 'item1',
  name: 'Report Q4.docx',
  size: DOCX_BYTES.length,
  lastModifiedDateTime: '2026-09-18T09:04:52Z',
  webUrl: 'https://contoso.sharepoint.com/Shared%20Documents/Report%20Q4.docx',
  file: { mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
  parentReference: { driveId: 'drive1' },
};

const parse = (res) => JSON.parse(res.content[0].text);

describe('SharePoint file transfer', () => {
  let workDir, otherDir, savedEnv;

  beforeEach(() => {
    workDir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'sp-work-')));
    otherDir = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'sp-other-')));
    savedEnv = {
      work: process.env.MCP_OUTLOOK_WORK_DIR,
      receipts: process.env.MCP_OUTLOOK_RECEIPTS_DIR,
      allowed: process.env.MCP_OUTLOOK_ALLOWED_WRITE_DIRS,
    };
    process.env.MCP_OUTLOOK_WORK_DIR = workDir;
    delete process.env.MCP_OUTLOOK_RECEIPTS_DIR;
    delete process.env.MCP_OUTLOOK_ALLOWED_WRITE_DIRS;
  });

  afterEach(() => {
    const restore = (key, value) => { if (value === undefined) delete process.env[key]; else process.env[key] = value; };
    restore('MCP_OUTLOOK_WORK_DIR', savedEnv.work);
    restore('MCP_OUTLOOK_RECEIPTS_DIR', savedEnv.receipts);
    restore('MCP_OUTLOOK_ALLOWED_WRITE_DIRS', savedEnv.allowed);
    fs.rmSync(workDir, { recursive: true, force: true });
    fs.rmSync(otherDir, { recursive: true, force: true });
  });

  describe('downloadSharePointFileTool', () => {
    it('requires a file reference', async () => {
      const { authManager } = mockGraphClient();
      const res = await downloadSharePointFileTool(authManager, {});
      expect(res.isError).toBe(true);
      expect(res.content[0].text).toContain('fileId');
    });

    it('requires driveId with fileId', async () => {
      const { authManager } = mockGraphClient();
      const res = await downloadSharePointFileTool(authManager, { fileId: 'item1' });
      expect(res.isError).toBe(true);
      expect(res.content[0].text).toContain('driveId');
    });

    it('saves the original bytes from /content and never selects downloadUrl', async () => {
      const { authManager, makeRequest, getBinary } = mockGraphClient(() => ITEM, () => DOCX_BYTES);

      const res = await downloadSharePointFileTool(authManager, { driveId: 'drive1', fileId: 'item1' });
      const out = parse(res);

      expect(out.success).toBe(true);
      expect(out.savedPath).toBe(path.join(workDir, 'Report Q4.docx'));
      expect(fs.readFileSync(out.savedPath).equals(DOCX_BYTES)).toBe(true);
      expect(out.bytes).toBe(DOCX_BYTES.length);
      expect(out.sha256).toBe(crypto.createHash('sha256').update(DOCX_BYTES).digest('hex'));
      expect(out.file).toMatchObject({ id: 'item1', driveId: 'drive1', name: 'Report Q4.docx' });

      expect(makeRequest.mock.calls[0][0]).toBe('/drives/drive1/items/item1');
      expect(makeRequest.mock.calls[0][1].select).not.toContain('downloadUrl');
      expect(getBinary).toHaveBeenCalledWith('/drives/drive1/items/item1/content');
      // nothing binary in the response itself
      expect(res.content[0].text.length).toBeLessThan(2000);
      expect(fs.readdirSync(workDir)).toEqual(['Report Q4.docx']);
    });

    it('resolves a sharing link and takes the drive from parentReference', async () => {
      const { authManager, makeRequest, getBinary } = mockGraphClient(() => ITEM, () => DOCX_BYTES);
      const url = 'https://contoso.sharepoint.com/:w:/g/IQAc4JStdWcl?e=abc';

      const out = parse(await downloadSharePointFileTool(authManager, { sharePointUrl: url }));

      const encoded = Buffer.from(url).toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
      expect(makeRequest.mock.calls[0][0]).toBe(`/shares/u!${encoded}/driveItem`);
      expect(getBinary).toHaveBeenCalledWith('/drives/drive1/items/item1/content');
      expect(out.file.driveId).toBe('drive1');
    });

    it('keeps an existing file by default and saves a numbered copy', async () => {
      const { authManager } = mockGraphClient(() => ITEM, () => DOCX_BYTES);
      fs.writeFileSync(path.join(workDir, 'Report Q4.docx'), 'older copy');

      const out = parse(await downloadSharePointFileTool(authManager, { driveId: 'drive1', fileId: 'item1' }));

      expect(out.savedPath).toBe(path.join(workDir, 'Report Q4 (2).docx'));
      expect(fs.readFileSync(path.join(workDir, 'Report Q4.docx'), 'utf8')).toBe('older copy');
    });

    it('overwrites or fails on an existing file when asked to', async () => {
      const { authManager, getBinary } = mockGraphClient(() => ITEM, () => DOCX_BYTES);
      const existing = path.join(workDir, 'Report Q4.docx');
      fs.writeFileSync(existing, 'older copy');

      const failed = await downloadSharePointFileTool(authManager, { driveId: 'drive1', fileId: 'item1', onExisting: 'fail' });
      expect(failed.isError).toBe(true);
      expect(getBinary).not.toHaveBeenCalled();
      expect(fs.readFileSync(existing, 'utf8')).toBe('older copy');

      const out = parse(await downloadSharePointFileTool(authManager, { driveId: 'drive1', fileId: 'item1', onExisting: 'overwrite' }));
      expect(out.savedPath).toBe(existing);
      expect(fs.readFileSync(existing).equals(DOCX_BYTES)).toBe(true);
    });

    it('refuses a destination outside the configured directories before downloading', async () => {
      const { authManager, getBinary } = mockGraphClient(() => ITEM, () => DOCX_BYTES);

      const res = await downloadSharePointFileTool(authManager, { driveId: 'drive1', fileId: 'item1', destDir: otherDir });

      expect(res.isError).toBe(true);
      expect(res.content[0].text).toContain('destDir');
      expect(getBinary).not.toHaveBeenCalled();
      expect(fs.readdirSync(otherDir)).toEqual([]);
    });

    it('saves into an allowed write directory under a given name', async () => {
      process.env.MCP_OUTLOOK_ALLOWED_WRITE_DIRS = otherDir;
      const { authManager } = mockGraphClient(() => ITEM, () => DOCX_BYTES);

      const out = parse(await downloadSharePointFileTool(authManager, {
        driveId: 'drive1', fileId: 'item1', destDir: otherDir, fileName: 'source.docx',
      }));

      expect(out.savedPath).toBe(path.join(otherDir, 'source.docx'));
      expect(fs.readFileSync(out.savedPath).equals(DOCX_BYTES)).toBe(true);
    });

    it('refuses folders', async () => {
      const { authManager, getBinary } = mockGraphClient(() => ({ ...ITEM, file: undefined, folder: { childCount: 3 } }));
      const res = await downloadSharePointFileTool(authManager, { driveId: 'drive1', fileId: 'item1' });
      expect(res.isError).toBe(true);
      expect(res.content[0].text).toContain('folder');
      expect(getBinary).not.toHaveBeenCalled();
    });

    it('returns the Graph error and leaves no partial file when the content request fails', async () => {
      const failure = mockGraphErrorResult({ status: 403, code: 'accessDenied', message: 'Access denied' });
      const { authManager } = mockGraphClient(() => ITEM, () => failure);

      const res = await downloadSharePointFileTool(authManager, { driveId: 'drive1', fileId: 'item1' });

      expect(res).toBe(failure);
      expect(fs.readdirSync(workDir)).toEqual([]);
    });
  });

  describe('uploadSharePointFileTool', () => {
    const uploadedItem = (name, size) => ({
      id: 'new1', name, size, webUrl: `https://contoso.sharepoint.com/Shared%20Documents/${encodeURIComponent(name)}`,
      parentReference: { driveId: 'drive1' },
    });
    const notFound = () => mockGraphErrorResult({ status: 404, code: 'itemNotFound', message: 'The resource could not be found.' });

    /** A fake upload endpoint that records each chunk and completes on the last one. */
    function fakeUploadEndpoint(name) {
      const chunks = [];
      const fetchImpl = vi.fn(async (url, init) => {
        const [, start, end, total] = init.headers['Content-Range'].match(/bytes (\d+)-(\d+)\/(\d+)/).map(Number);
        chunks.push({ url, start, end, total, body: Buffer.from(init.body), headers: init.headers });
        if (end + 1 === total) {
          return new Response(JSON.stringify(uploadedItem(name, total)), { status: 201, headers: { 'content-type': 'application/json' } });
        }
        return new Response(JSON.stringify({ nextExpectedRanges: [`${end + 1}-`] }), { status: 202 });
      });
      return { fetchImpl, chunks };
    }

    function graphFor(existing) {
      return mockGraphClient((requestPath, options, method) => {
        if (method === 'POST' && requestPath.endsWith('/createUploadSession')) {
          return { uploadUrl: 'https://upload.example/session-1' };
        }
        return existing || notFound();
      });
    }

    it('validates its arguments', async () => {
      const { authManager } = graphFor();
      const local = path.join(workDir, 'a.docx');
      fs.writeFileSync(local, DOCX_BYTES);

      for (const [args, word] of [
        [{ driveId: 'drive1' }, 'localPath'],
        [{ localPath: 'a.docx', driveId: 'drive1' }, 'absolute'],
        [{ localPath: local }, 'driveId'],
        [{ localPath: local, driveId: 'drive1', conflictBehavior: 'clobber' }, 'conflictBehavior'],
        [{ localPath: path.join(workDir, 'missing.docx'), driveId: 'drive1' }, 'no such file'],
      ]) {
        const res = await uploadSharePointFileTool(authManager, args);
        expect(res.isError).toBe(true);
        expect(res.content[0].text).toContain(word);
      }
    });

    it('refuses to upload a file from outside the configured directories', async () => {
      const { authManager, makeRequest } = graphFor();
      const outside = path.join(otherDir, 'secret.txt');
      fs.writeFileSync(outside, 'do not send');
      const { fetchImpl } = fakeUploadEndpoint('secret.txt');

      const res = await uploadSharePointFileTool(authManager, { localPath: outside, driveId: 'drive1' }, { fetchImpl });

      expect(res.isError).toBe(true);
      expect(res.content[0].text).toContain('MCP_OUTLOOK_ALLOWED_WRITE_DIRS');
      expect(makeRequest).not.toHaveBeenCalled();
      expect(fetchImpl).not.toHaveBeenCalled();
    });

    it('refuses a symlink in the work directory that points outside it', async () => {
      const { authManager, makeRequest } = graphFor();
      const outside = path.join(otherDir, 'secret.txt');
      fs.writeFileSync(outside, 'do not send');
      const link = path.join(workDir, 'innocent.txt');
      fs.symlinkSync(outside, link);

      const res = await uploadSharePointFileTool(authManager, { localPath: link, driveId: 'drive1' });

      expect(res.isError).toBe(true);
      expect(makeRequest).not.toHaveBeenCalled();
    });

    it('uploads a small file into a folder in one chunk without an Authorization header', async () => {
      const { authManager, makeRequest } = graphFor();
      const local = path.join(workDir, 'Report Q4 Clean.docx');
      fs.writeFileSync(local, DOCX_BYTES);
      const { fetchImpl, chunks } = fakeUploadEndpoint('Report Q4 Clean.docx');

      const out = parse(await uploadSharePointFileTool(
        authManager, { localPath: local, driveId: 'drive1', parentItemId: 'folder9' }, { fetchImpl }
      ));

      const target = '/drives/drive1/items/folder9:/Report%20Q4%20Clean.docx:';
      expect(makeRequest.mock.calls[0][0]).toBe(target); // existence check for 'fail'
      expect(makeRequest.mock.calls[1]).toEqual([
        `${target}/createUploadSession`,
        { body: { item: { '@microsoft.graph.conflictBehavior': 'fail' } } },
        'POST',
      ]);
      expect(chunks).toHaveLength(1);
      expect(chunks[0].url).toBe('https://upload.example/session-1');
      expect(chunks[0].body.equals(DOCX_BYTES)).toBe(true);
      expect(Object.keys(chunks[0].headers).map(h => h.toLowerCase())).not.toContain('authorization');
      expect(out.success).toBe(true);
      expect(out.file).toMatchObject({ id: 'new1', driveId: 'drive1', name: 'Report Q4 Clean.docx', size: DOCX_BYTES.length });
      expect(out.bytes).toBe(DOCX_BYTES.length);
    });

    it('streams a large file in 320 KiB-aligned chunks that reassemble exactly', async () => {
      const { authManager } = graphFor();
      const big = crypto.randomBytes(7 * 1024 * 1024 + 123);
      const local = path.join(workDir, 'big.docx');
      fs.writeFileSync(local, big);
      const { fetchImpl, chunks } = fakeUploadEndpoint('renamed.docx');

      const out = parse(await uploadSharePointFileTool(
        authManager, { localPath: local, driveId: 'drive1', fileName: 'renamed.docx' }, { fetchImpl }
      ));

      expect(chunks).toHaveLength(3);
      for (const chunk of chunks.slice(0, -1)) expect(chunk.body.length % (320 * 1024)).toBe(0);
      expect(chunks.map(c => c.start)).toEqual([0, chunks[0].body.length, chunks[0].body.length * 2]);
      expect(chunks.every(c => c.total === big.length)).toBe(true);
      expect(Buffer.concat(chunks.map(c => c.body)).equals(big)).toBe(true);
      expect(out.file.name).toBe('renamed.docx');
    });

    it('uploads into the drive root when no folder is given', async () => {
      const { authManager, makeRequest } = graphFor();
      const local = path.join(workDir, 'a.docx');
      fs.writeFileSync(local, DOCX_BYTES);
      const { fetchImpl } = fakeUploadEndpoint('a.docx');

      await uploadSharePointFileTool(authManager, { localPath: local, driveId: 'drive1' }, { fetchImpl });

      expect(makeRequest.mock.calls[1][0]).toBe('/drives/drive1/root:/a.docx:/createUploadSession');
    });

    it('stops before sending anything when the name exists and conflictBehavior is fail', async () => {
      const { authManager, makeRequest } = graphFor({ id: 'old1', name: 'a.docx', webUrl: 'https://contoso.sharepoint.com/a.docx' });
      const local = path.join(workDir, 'a.docx');
      fs.writeFileSync(local, DOCX_BYTES);
      const { fetchImpl } = fakeUploadEndpoint('a.docx');

      const res = await uploadSharePointFileTool(authManager, { localPath: local, driveId: 'drive1' }, { fetchImpl });

      expect(res.isError).toBe(true);
      expect(res.content[0].text).toContain('already exists');
      expect(res._errorDetails).toMatchObject({ code: 'NAME_CONFLICT', existingItemId: 'old1' });
      expect(makeRequest).toHaveBeenCalledTimes(1);
      expect(fetchImpl).not.toHaveBeenCalled();
    });

    it('skips the existence check and passes replace through to the session', async () => {
      const { authManager, makeRequest } = graphFor({ id: 'old1', name: 'a.docx' });
      const local = path.join(workDir, 'a.docx');
      fs.writeFileSync(local, DOCX_BYTES);
      const { fetchImpl, chunks } = fakeUploadEndpoint('a.docx');

      const out = parse(await uploadSharePointFileTool(
        authManager, { localPath: local, driveId: 'drive1', conflictBehavior: 'replace' }, { fetchImpl }
      ));

      expect(makeRequest).toHaveBeenCalledTimes(1);
      expect(makeRequest.mock.calls[0][1].body.item['@microsoft.graph.conflictBehavior']).toBe('replace');
      expect(chunks).toHaveLength(1);
      expect(out.conflictBehavior).toBe('replace');
    });

    it('reports a failed chunk with its status', async () => {
      const { authManager } = graphFor();
      const local = path.join(workDir, 'a.docx');
      fs.writeFileSync(local, DOCX_BYTES);
      const fetchImpl = vi.fn(async () => new Response('quota exceeded', { status: 507 }));

      const res = await uploadSharePointFileTool(authManager, { localPath: local, driveId: 'drive1' }, { fetchImpl });

      expect(res.isError).toBe(true);
      expect(res.content[0].text).toContain('HTTP 507');
      expect(res._errorDetails).toMatchObject({ code: 'UPLOAD_FAILED', status: 507 });
    });

    it('returns the Graph error when the upload session cannot be created', async () => {
      const denied = mockGraphErrorResult({ status: 403, code: 'accessDenied', message: 'Access denied', method: 'POST' });
      const { authManager } = mockGraphClient((requestPath, options, method) => (method === 'POST' ? denied : notFound()));
      const local = path.join(workDir, 'a.docx');
      fs.writeFileSync(local, DOCX_BYTES);

      const res = await uploadSharePointFileTool(authManager, { localPath: local, driveId: 'drive1' });

      expect(res).toBe(denied);
    });
  });
});
