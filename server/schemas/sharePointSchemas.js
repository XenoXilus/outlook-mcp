/**
 * SharePoint-related MCP tool schemas
 * 
 * This module contains all JSON schemas for SharePoint file operations using the same
 * authenticated session as Outlook.
 */

export const getSharePointFileSchema = {
  name: 'outlook_get_sharepoint_file',
  description: 'Fetch a SharePoint file using the same authenticated session as Outlook. Handles sharing links from emails. Either sharePointUrl OR fileId must be provided.',
  inputSchema: {
    type: 'object',
    properties: {
      sharePointUrl: {
        type: 'string',
        description: 'SharePoint sharing URL from email (e.g., https://company.sharepoint.com/:w:/s/sitename/...). Required if fileId is not provided.',
      },
      fileId: {
        type: 'string',
        description: 'Direct file ID if known. Required if sharePointUrl is not provided.',
      },
      driveId: {
        type: 'string',
        description: 'Drive ID for direct file access (defaults to user\'s OneDrive)',
      },
      downloadContent: {
        type: 'boolean',
        description: 'Whether to download and include file content as base64 (max 50MB)',
        default: false,
      },
    },
  },
};

export const listSharePointFilesSchema = {
  name: 'outlook_list_sharepoint_files',
  description: 'List files in SharePoint sites or OneDrive folders using the same authenticated session',
  inputSchema: {
    type: 'object',
    properties: {
      siteId: {
        type: 'string',
        description: 'SharePoint site ID (optional)',
      },
      driveId: {
        type: 'string',
        description: 'Drive ID (defaults to user\'s OneDrive if not specified)',
      },
      folderId: {
        type: 'string',
        description: 'Specific folder ID to list contents of',
      },
      limit: {
        type: 'number',
        description: 'Maximum number of files to return',
        default: 50,
        minimum: 1,
        maximum: 200,
      },
      orderBy: {
        type: 'string',
        description: 'Field to order results by',
        default: 'name',
        enum: ['name', 'lastModifiedDateTime', 'size', 'createdDateTime'],
      },
    },
  },
};

export const resolveSharePointLinkSchema = {
  name: 'outlook_resolve_sharepoint_link',
  description: 'Resolve SharePoint sharing links from emails to get file metadata without downloading',
  inputSchema: {
    type: 'object',
    properties: {
      sharePointUrl: {
        type: 'string',
        description: 'SharePoint sharing URL to resolve',
      },
      includePermissions: {
        type: 'boolean',
        description: 'Whether to include sharing permissions information',
        default: false,
      },
    },
    required: ['sharePointUrl'],
  },
};

export const downloadSharePointFileSchema = {
  name: 'outlook_download_sharepoint_file',
  description: 'Download a SharePoint or OneDrive file to disk as its original bytes (never through the response). Give driveId and fileId (from outlook_list_sharepoint_files), or a sharePointUrl sharing link. Saves into the work directory unless destDir is given, and returns the saved path, byte count and sha256.',
  inputSchema: {
    type: 'object',
    properties: {
      driveId: {
        type: 'string',
        description: 'Drive ID of the document library. Required with fileId.',
      },
      fileId: {
        type: 'string',
        description: 'Item ID of the file. Required if sharePointUrl is not provided.',
      },
      sharePointUrl: {
        type: 'string',
        description: 'SharePoint sharing link to the file. Required if fileId is not provided.',
      },
      destDir: {
        type: 'string',
        description: 'Absolute directory to save into. Must be inside the work directory or a directory listed in MCP_OUTLOOK_ALLOWED_WRITE_DIRS. Defaults to the work directory.',
      },
      fileName: {
        type: 'string',
        description: 'Name to save the file under. Defaults to its SharePoint name.',
      },
      onExisting: {
        type: 'string',
        description: 'What to do when the destination file exists: rename saves as "name (2).ext", overwrite replaces it, fail returns an error.',
        default: 'rename',
        enum: ['rename', 'overwrite', 'fail'],
      },
    },
  },
};

export const uploadSharePointFileSchema = {
  name: 'outlook_upload_sharepoint_file',
  description: 'Upload a local file into a SharePoint document library or OneDrive folder, streamed from disk (any size up to 250 MB). The file must be inside the work directory or a directory listed in MCP_OUTLOOK_ALLOWED_WRITE_DIRS. Fails if the name already exists unless conflictBehavior says otherwise.',
  inputSchema: {
    type: 'object',
    properties: {
      localPath: {
        type: 'string',
        description: 'Absolute path of the local file to upload.',
      },
      driveId: {
        type: 'string',
        description: 'Drive ID of the target document library (from outlook_list_sharepoint_files).',
      },
      parentItemId: {
        type: 'string',
        description: 'Item ID of the target folder. Omit to upload into the drive root.',
      },
      fileName: {
        type: 'string',
        description: 'Name to give the file in SharePoint. Defaults to the local file name.',
      },
      conflictBehavior: {
        type: 'string',
        description: 'What to do when a file with this name exists in the folder: fail returns an error, replace overwrites it (SharePoint keeps the previous version in history), rename lets SharePoint pick a unique name.',
        default: 'fail',
        enum: ['fail', 'replace', 'rename'],
      },
    },
    required: ['localPath', 'driveId'],
  },
};

// Export all SharePoint schemas as an array for easy iteration
export const sharePointSchemas = [
  getSharePointFileSchema,
  listSharePointFilesSchema,
  resolveSharePointLinkSchema,
  downloadSharePointFileSchema,
  uploadSharePointFileSchema,
];

// Export mapping for quick lookup
export const sharePointSchemaMap = {
  'outlook_get_sharepoint_file': getSharePointFileSchema,
  'outlook_list_sharepoint_files': listSharePointFilesSchema,
  'outlook_resolve_sharepoint_link': resolveSharePointLinkSchema,
  'outlook_download_sharepoint_file': downloadSharePointFileSchema,
  'outlook_upload_sharepoint_file': uploadSharePointFileSchema,
};
