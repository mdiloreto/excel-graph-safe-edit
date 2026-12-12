import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { type CallToolResult } from '@modelcontextprotocol/sdk/types.js';
import { z } from 'zod';
import { type CliArgs } from './args.js';
import { patchRange } from './cli.js';
import { buildAuthConfig, type AuthConfig } from './config.js';
import {
  itemPathByDrivePath,
  itemPathById,
  searchPath,
  workbookRangePath,
  worksheetsPath,
  worksheetTablesPath,
} from './excel.js';
import { graphRequest } from './graph.js';
import { createAndUploadLocalFile } from './local-file.js';
import { createAndUploadWordDocument, type WordDocumentModel } from './word.js';
import {
  exportDriveItemPdf,
  readRemoteWordDocument,
  safeEditRemoteWordDocument,
  WordETagConflictError,
} from './word-edit.js';

const MCP_SERVER_NAME = 'excel-graph-safe-edit';
const MCP_SERVER_VERSION = '0.1.0';
const LOGIN_HINT = "Run 'excel-graph-safe-edit login' in a terminal first to authenticate.";

export interface McpToolDependencies {
  graph: (config: AuthConfig, path: string, options?: RequestInit) => Promise<unknown>;
  patchRange: (config: AuthConfig, args: CliArgs) => ReturnType<typeof patchRange>;
  readWord: typeof readRemoteWordDocument;
  editWord: typeof safeEditRemoteWordDocument;
  createWord: typeof createAndUploadWordDocument;
  exportPdf: typeof exportDriveItemPdf;
  uploadFile: typeof createAndUploadLocalFile;
}

export interface McpServerOptions {
  readOnly?: boolean;
  authConfigOptions?: Parameters<typeof buildAuthConfig>[0];
  resolveAuthConfig?: () => AuthConfig;
  dependencies?: Partial<McpToolDependencies>;
}

const graphCellSchema = z.union([
  z.string(),
  z.boolean(),
  z.number().finite(),
  z.null(),
]);

const wordEditOperationSchema = z.discriminatedUnion('op', [
  z.object({
    op: z.literal('replace_paragraph'),
    paragraphIndex: z.number().int().nonnegative(),
    newText: z.string(),
    allowReplacingNonText: z.boolean().optional(),
  }),
  z.object({
    op: z.literal('replace_text'),
    paragraphIndex: z.number().int().nonnegative(),
    find: z.string().min(1),
    replace: z.string(),
    replaceAllInParagraph: z.boolean().optional(),
  }),
]);

const wordMetadataEntrySchema = z.object({
  label: z.string().min(1),
  value: z.string().min(1),
});

const wordDocumentSectionSchema = z.object({
  heading: z.string().min(1),
  paragraphs: z.array(z.string()).optional(),
  bullets: z.array(z.string()).optional(),
});

function isReadOnlyEnv(environment: NodeJS.ProcessEnv = process.env): boolean {
  return environment.EXCEL_GRAPH_READ_ONLY === '1' || environment.EXCEL_GRAPH_READ_ONLY === 'true';
}

function defaultDependencies(): McpToolDependencies {
  return {
    graph: (config, path, options) => graphRequest(config, path, options),
    patchRange: (config, args) => patchRange(config, args),
    readWord: (config, input, dependencies) => readRemoteWordDocument(config, input, dependencies),
    editWord: (config, input, dependencies) => safeEditRemoteWordDocument(config, input, dependencies),
    createWord: (config, input) => createAndUploadWordDocument(config, input),
    exportPdf: (config, input, dependencies) => exportDriveItemPdf(config, input, dependencies),
    uploadFile: (config, input, dependencies) => createAndUploadLocalFile(config, input, dependencies),
  };
}

function needsLoginHint(message: string): boolean {
  return message.includes('Missing Microsoft public client id')
    || message.includes('Noninteractive authentication failed')
    || message.includes('Persistent token storage is not supported');
}

function formatSuccess(payload: unknown): CallToolResult {
  return {
    content: [{ type: 'text', text: JSON.stringify(payload) }],
  };
}

function formatError(error: unknown): CallToolResult {
  const rawMessage = error instanceof Error ? error.message : String(error);
  const message = needsLoginHint(rawMessage) ? `${rawMessage} ${LOGIN_HINT}` : rawMessage;
  const body: Record<string, unknown> = {
    error: message,
    ...(error instanceof WordETagConflictError
      ? { code: 'ETAG_CONFLICT', ...(error.backupPath ? { backupPath: error.backupPath } : {}) }
      : {}),
  };
  return {
    isError: true,
    content: [{ type: 'text', text: JSON.stringify(body) }],
  };
}

export function createMcpServer(options: McpServerOptions = {}): McpServer {
  const readOnly = options.readOnly ?? isReadOnlyEnv();
  const deps: McpToolDependencies = {
    ...defaultDependencies(),
    ...options.dependencies,
  };

  const getAuthConfig = (): AuthConfig => {
    const resolved = options.resolveAuthConfig
      ? options.resolveAuthConfig()
      : buildAuthConfig({ ...options.authConfigOptions, allowInteractive: false });
    return { ...resolved, allowInteractive: false };
  };

  const runTool = async (handler: (config: AuthConfig) => Promise<unknown>): Promise<CallToolResult> => {
    try {
      const config = getAuthConfig();
      const result = await handler(config);
      return formatSuccess(result);
    } catch (error) {
      return formatError(error);
    }
  };

  const server = new McpServer({
    name: MCP_SERVER_NAME,
    version: MCP_SERVER_VERSION,
  });

  // ---------------------------------------------------------------------------
  // Read-only & local-export tools (8 tools; registered in all modes)
  // ---------------------------------------------------------------------------

  server.registerTool(
    'drive_whoami',
    {
      description: 'Return the signed-in Microsoft account profile and default OneDrive metadata.',
      annotations: { readOnlyHint: true, openWorldHint: true },
    },
    async () => runTool(async (config) => {
      const [drive, me] = await Promise.all([
        deps.graph(config, '/me/drive'),
        deps.graph(config, '/me'),
      ]);
      return { me, drive };
    }),
  );

  server.registerTool(
    'drive_search',
    {
      description: "Search files and folders in the signed-in user's OneDrive.",
      inputSchema: {
        query: z.string().min(1).describe('Search query string'),
      },
      annotations: { readOnlyHint: true, openWorldHint: true },
    },
    async ({ query }) => runTool((config) => deps.graph(config, searchPath(query))),
  );

  server.registerTool(
    'drive_get_metadata',
    {
      description: 'Get Microsoft Graph DriveItem metadata (including eTag) by itemId or OneDrive path.',
      inputSchema: {
        itemId: z.string().min(1).optional().describe('DriveItem ID (mutually exclusive with path)'),
        driveId: z.string().min(1).optional().describe('Optional SharePoint or non-default drive ID (requires itemId)'),
        path: z.string().min(1).optional().describe("OneDrive path relative to the current user's drive root (mutually exclusive with itemId)"),
      },
      annotations: { readOnlyHint: true, openWorldHint: true },
    },
    async ({ itemId, driveId, path }) => runTool((config) => {
      if (itemId && path) {
        throw new Error('Use exactly one of itemId or path');
      }
      if (!itemId && !path) {
        throw new Error('Provide exactly one of itemId or path');
      }
      if (driveId && !itemId) {
        throw new Error('driveId requires itemId');
      }
      const graphPath = path ? itemPathByDrivePath(path) : itemPathById(itemId as string, driveId);
      return deps.graph(config, graphPath);
    }),
  );

  server.registerTool(
    'excel_list_worksheets',
    {
      description: 'List worksheets in an Excel workbook on OneDrive or SharePoint.',
      inputSchema: {
        itemId: z.string().min(1).describe('Workbook DriveItem ID'),
        driveId: z.string().min(1).optional().describe('Optional SharePoint or non-default drive ID'),
      },
      annotations: { readOnlyHint: true, openWorldHint: true },
    },
    async ({ itemId, driveId }) => runTool((config) => deps.graph(config, worksheetsPath(itemId, driveId))),
  );

  server.registerTool(
    'excel_list_tables',
    {
      description: 'List Excel tables in a specific worksheet.',
      inputSchema: {
        itemId: z.string().min(1).describe('Workbook DriveItem ID'),
        sheet: z.string().min(1).describe('Worksheet name'),
        driveId: z.string().min(1).optional().describe('Optional SharePoint or non-default drive ID'),
      },
      annotations: { readOnlyHint: true, openWorldHint: true },
    },
    async ({ itemId, sheet, driveId }) => runTool((config) => deps.graph(config, worksheetTablesPath(itemId, sheet, driveId))),
  );

  server.registerTool(
    'excel_read_range',
    {
      description: 'Read cell values, formulas, and formatted text from a bounded Excel worksheet range.',
      inputSchema: {
        itemId: z.string().min(1).describe('Workbook DriveItem ID'),
        sheet: z.string().min(1).describe('Worksheet name'),
        address: z.string().min(1).describe('A1-style range address (e.g. A1:C10)'),
        driveId: z.string().min(1).optional().describe('Optional SharePoint or non-default drive ID'),
      },
      annotations: { readOnlyHint: true, openWorldHint: true },
    },
    async ({ itemId, sheet, address, driveId }) => runTool((config) => deps.graph(config, workbookRangePath(itemId, sheet, address, driveId))),
  );

  server.registerTool(
    'word_read_document',
    {
      description: 'Download and inspect a Word (.docx) document on OneDrive or SharePoint, returning metadata, eTag, SHA-256, and indexed paragraph outline.',
      inputSchema: {
        itemId: z.string().min(1).describe('Word document DriveItem ID'),
        driveId: z.string().min(1).optional().describe('Optional SharePoint or non-default drive ID'),
      },
      annotations: { readOnlyHint: true, openWorldHint: true },
    },
    async ({ itemId, driveId }) => runTool((config) => deps.readWord(config, {
      itemId,
      ...(driveId ? { driveId } : {}),
    })),
  );

  server.registerTool(
    'drive_export_pdf',
    {
      description: 'Export a DriveItem from Microsoft Graph as PDF to a new local file without overwriting existing files. Available in read-only mode because it never modifies remote files.',
      inputSchema: {
        itemId: z.string().min(1).describe('DriveItem ID to export'),
        driveId: z.string().min(1).optional().describe('Optional SharePoint or non-default drive ID'),
        outputPath: z.string().min(1).describe('Destination local file path (must not already exist)'),
      },
      annotations: {
        readOnlyHint: false,
        destructiveHint: false,
        idempotentHint: false,
        openWorldHint: true,
      },
    },
    async ({ itemId, driveId, outputPath }) => runTool((config) => deps.exportPdf(config, {
      itemId,
      ...(driveId ? { driveId } : {}),
      outputPath,
    })),
  );

  // ---------------------------------------------------------------------------
  // Write tools (4 tools; omitted when readOnly is true)
  // ---------------------------------------------------------------------------

  if (!readOnly) {
    server.registerTool(
      'excel_patch_range',
      {
        description: 'Backup-first, bounded (<=10,000 cells), post-write verified Excel range update. Provide exactly one of values or formulas.',
        inputSchema: {
          itemId: z.string().min(1).describe('Workbook DriveItem ID'),
          driveId: z.string().min(1).optional().describe('Optional SharePoint or non-default drive ID'),
          sheet: z.string().min(1).describe('Worksheet name'),
          address: z.string().min(1).describe('Bounded A1-style target range (e.g. A1:B2)'),
          values: z.array(z.array(graphCellSchema)).optional().describe('2D matrix of cell values (null leaves cell unchanged)'),
          formulas: z.array(z.array(graphCellSchema)).optional().describe('2D matrix of Excel formulas (null leaves cell unchanged)'),
          backupDir: z.string().min(1).optional().describe('Optional local directory for pre-write backup'),
        },
        annotations: {
          readOnlyHint: false,
          destructiveHint: false,
          idempotentHint: true,
          openWorldHint: true,
        },
      },
      async ({ itemId, driveId, sheet, address, values, formulas, backupDir }) => runTool((config) => {
        if ((values !== undefined) === (formulas !== undefined)) {
          throw new Error('Provide exactly one of values or formulas');
        }
        const cliArgs: CliArgs = {
          _: ['patch-range'],
          item_id: itemId,
          ...(driveId ? { drive_id: driveId } : {}),
          sheet,
          address,
          ...(values !== undefined ? { values_json: JSON.stringify(values) } : {}),
          ...(formulas !== undefined ? { formulas_json: JSON.stringify(formulas) } : {}),
          ...(backupDir ? { backup_dir: backupDir } : {}),
        };
        return deps.patchRange(config, cliArgs);
      }),
    );

    server.registerTool(
      'word_edit_document',
      {
        description: 'Backup-first, ETag-guarded (If-Match), surgical OOXML Word (.docx) editor with post-upload byte/SHA-256 verification.',
        inputSchema: {
          itemId: z.string().min(1).describe('Word document DriveItem ID'),
          driveId: z.string().min(1).optional().describe('Optional SharePoint or non-default drive ID'),
          requiredETag: z.string().min(1).describe('Expected DriveItem eTag from word_read_document or drive_get_metadata'),
          edits: z.array(wordEditOperationSchema).min(1).max(200).describe('Ordered surgical paragraph/text edit operations'),
          backupDir: z.string().min(1).optional().describe('Optional local directory for pre-write DOCX backup'),
        },
        annotations: {
          readOnlyHint: false,
          destructiveHint: false,
          idempotentHint: false,
          openWorldHint: true,
        },
      },
      async ({ itemId, driveId, requiredETag, edits, backupDir }) => runTool((config) => deps.editWord(config, {
        itemId,
        ...(driveId ? { driveId } : {}),
        requiredETag,
        edits,
        ...(backupDir ? { backupDir } : {}),
      })),
    );

    server.registerTool(
      'word_create_document',
      {
        description: 'Create a deterministic Word (.docx) document and upload it to OneDrive/SharePoint with no-overwrite create-or-verify-identical semantics.',
        inputSchema: {
          path: z.string().min(1).describe('Target OneDrive/SharePoint file path ending in .docx'),
          driveId: z.string().min(1).optional().describe('Optional SharePoint or non-default drive ID'),
          title: z.string().min(1).describe('Document title'),
          metadata: z.array(wordMetadataEntrySchema).optional().describe('Optional key/value metadata table entries'),
          sections: z.array(wordDocumentSectionSchema).min(1).describe('Document sections containing paragraphs and/or bullets'),
        },
        annotations: {
          readOnlyHint: false,
          destructiveHint: false,
          idempotentHint: true,
          openWorldHint: true,
        },
      },
      async ({ path, driveId, title, metadata, sections }) => runTool((config) => {
        const model: WordDocumentModel = {
          schemaVersion: 1,
          title,
          ...(metadata ? { metadata } : {}),
          sections,
        };
        return deps.createWord(config, {
          model,
          path,
          ...(driveId ? { driveId } : {}),
        });
      }),
    );

    server.registerTool(
      'drive_upload_file',
      {
        description: 'Securely read a private local file and upload it to OneDrive/SharePoint with no-overwrite create-or-verify-identical semantics.',
        inputSchema: {
          inputFile: z.string().min(1).describe('Secure local file path (non-symlink, owner-only permissions)'),
          path: z.string().min(1).describe('Target OneDrive/SharePoint file path'),
          driveId: z.string().min(1).optional().describe('Optional SharePoint or non-default drive ID'),
        },
        annotations: {
          readOnlyHint: false,
          destructiveHint: false,
          idempotentHint: true,
          openWorldHint: true,
        },
      },
      async ({ inputFile, path, driveId }) => runTool((config) => deps.uploadFile(config, {
        inputFile,
        path,
        ...(driveId ? { driveId } : {}),
      })),
    );
  }

  return server;
}

export async function startMcpStdioServer(options: McpServerOptions = {}): Promise<McpServer> {
  const server = createMcpServer(options);
  const transport = new StdioServerTransport();
  await server.connect(transport);
  return server;
}
