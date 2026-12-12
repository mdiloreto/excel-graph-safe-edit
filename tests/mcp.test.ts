import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { type LocalBackup } from '../src/backup.js';
import { buildAuthConfig, type AuthConfig } from '../src/config.js';
import { type VerifiedDriveItem } from '../src/drive.js';
import { createMcpServer, type McpServerOptions, type McpToolDependencies } from '../src/mcp.js';
import {
  WordETagConflictError,
  type PdfExportResult,
  type RemoteWordDocument,
  type SafeWordEditResult,
} from '../src/word-edit.js';

const READ_ONLY_TOOL_NAMES = [
  'drive_whoami',
  'drive_search',
  'drive_get_metadata',
  'excel_list_worksheets',
  'excel_list_tables',
  'excel_read_range',
  'word_read_document',
  'drive_export_pdf',
] as const;

const WRITE_TOOL_NAMES = [
  'excel_patch_range',
  'word_edit_document',
  'word_create_document',
  'drive_upload_file',
] as const;

const ALL_TOOL_NAMES = [...READ_ONLY_TOOL_NAMES, ...WRITE_TOOL_NAMES] as const;

const testAuthConfig: AuthConfig = buildAuthConfig({
  clientId: 'test-client-id',
  noPersist: true,
  allowInteractive: false,
});

const sampleBackup: LocalBackup = {
  path: '/safe/backups/file.xlsx',
  bytes: 1024,
  sha256: 'a'.repeat(64),
  item: { id: 'item-1', name: 'budget.xlsx', driveId: 'drive-1', eTag: '"etag-1"' },
};

const sampleVerifiedItem: VerifiedDriveItem = {
  id: 'item-new',
  name: 'report.docx',
  size: 2048,
  driveId: 'drive-1',
  sha256: 'b'.repeat(64),
  verified: true,
};

const sampleWordDoc: RemoteWordDocument = {
  id: 'doc-1',
  name: 'notes.docx',
  size: 4096,
  eTag: '"etag-word-1"',
  webUrl: 'https://onedrive.live.com/edit?id=doc-1',
  driveId: 'drive-1',
  sha256: 'c'.repeat(64),
  outline: {
    paragraphCount: 1,
    tableCount: 0,
    paragraphs: [
      {
        index: 0,
        location: 'body',
        style: 'Normal',
        isListItem: false,
        text: 'Hello world',
        hasNonTextElements: false,
      },
    ],
  },
};

const sampleWordEditResult: SafeWordEditResult = {
  id: 'doc-1',
  name: 'notes.docx',
  size: 4100,
  driveId: 'drive-1',
  previousETag: '"etag-word-1"',
  eTag: '"etag-word-2"',
  sha256: 'd'.repeat(64),
  backup: sampleBackup,
  appliedEdits: [
    {
      op: 'replace_text',
      paragraphIndex: 0,
      previousText: 'Hello world',
      newText: 'Hello MCP',
      occurrencesReplaced: 1,
    },
  ],
  verified: true,
};

const samplePdfResult: PdfExportResult = {
  path: '/tmp/exported.pdf',
  bytes: 8192,
  sha256: 'e'.repeat(64),
  itemId: 'doc-1',
  driveId: 'drive-1',
};

function createMockDependencies(): McpToolDependencies {
  return {
    graph: vi.fn(async (_config: AuthConfig, path: string) => ({ path })),
    patchRange: vi.fn(async () => ({
      backup: sampleBackup,
      patch: { transport: 'confirmed' as const, verificationMatched: true as const },
      verification: { address: 'Sheet 1!A1:B1', values: [['North', 42]] },
    })),
    readWord: vi.fn(async () => sampleWordDoc),
    editWord: vi.fn(async () => sampleWordEditResult),
    createWord: vi.fn(async () => sampleVerifiedItem),
    exportPdf: vi.fn(async () => samplePdfResult),
    uploadFile: vi.fn(async () => sampleVerifiedItem),
  };
}

async function connectTestClient(options: McpServerOptions = {}) {
  const server = createMcpServer({
    resolveAuthConfig: () => testAuthConfig,
    ...options,
  });
  const client = new Client({ name: 'test-client', version: '0.1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await Promise.all([
    server.connect(serverTransport),
    client.connect(clientTransport),
  ]);
  return {
    client,
    server,
    close: async () => {
      await Promise.all([client.close(), server.close()]);
    },
  };
}

function parseJsonToolText(result: Awaited<ReturnType<Client['callTool']>>): unknown {
  const content = result.content as Array<{ type: string; text?: string }>;
  expect(content).toHaveLength(1);
  expect(content[0]?.type).toBe('text');
  return JSON.parse(content[0]?.text ?? '');
}

afterEach(() => {
  vi.restoreAllMocks();
});

describe('MCP server tool registration', () => {
  it('registers all 12 tools with expected annotations in full mode', async () => {
    const { client, close } = await connectTestClient({ readOnly: false });
    try {
      const { tools } = await client.listTools();
      const names = tools.map((tool) => tool.name);
      expect(names).toHaveLength(12);
      expect(names).toEqual(expect.arrayContaining([...ALL_TOOL_NAMES]));

      const byName = new Map(tools.map((tool) => [tool.name, tool]));
      for (const name of READ_ONLY_TOOL_NAMES) {
        const tool = byName.get(name);
        expect(tool).toBeDefined();
        if (name === 'drive_export_pdf') {
          expect(tool?.annotations?.readOnlyHint).toBe(false);
          expect(tool?.annotations?.destructiveHint).toBe(false);
          expect(tool?.annotations?.openWorldHint).toBe(true);
        } else {
          expect(tool?.annotations?.readOnlyHint).toBe(true);
          expect(tool?.annotations?.openWorldHint).toBe(true);
        }
      }
      for (const name of WRITE_TOOL_NAMES) {
        const tool = byName.get(name);
        expect(tool).toBeDefined();
        expect(tool?.annotations?.readOnlyHint).toBe(false);
        expect(tool?.annotations?.destructiveHint).toBe(false);
        expect(tool?.annotations?.openWorldHint).toBe(true);
      }
    } finally {
      await close();
    }
  });

  it('registers only the 8 read-only/export tools and omits all 4 write tools when readOnly is true', async () => {
    const { client, close } = await connectTestClient({ readOnly: true });
    try {
      const { tools } = await client.listTools();
      const names = tools.map((tool) => tool.name);
      expect(names).toHaveLength(8);
      expect(names).toEqual(expect.arrayContaining([...READ_ONLY_TOOL_NAMES]));
      for (const writeName of WRITE_TOOL_NAMES) {
        expect(names).not.toContain(writeName);
      }
    } finally {
      await close();
    }
  });
});

describe('MCP server tool delegation and stdio safety', () => {
  it('delegates all 12 tools cleanly and never writes to stdout', async () => {
    const stdoutSpy = vi.spyOn(process.stdout, 'write').mockReturnValue(true);
    const consoleLogSpy = vi.spyOn(console, 'log').mockImplementation(() => undefined);
    const deps = createMockDependencies();
    const { client, close } = await connectTestClient({ readOnly: false, dependencies: deps });

    try {
      // 1. drive_whoami
      const whoamiResult = await client.callTool({ name: 'drive_whoami', arguments: {} });
      expect(whoamiResult.isError).toBeFalsy();
      expect(parseJsonToolText(whoamiResult)).toEqual({
        me: { path: '/me' },
        drive: { path: '/me/drive' },
      });

      // 2. drive_search
      const searchResult = await client.callTool({ name: 'drive_search', arguments: { query: 'budget' } });
      expect(searchResult.isError).toBeFalsy();
      expect(parseJsonToolText(searchResult)).toEqual({
        path: "/me/drive/root/search(q='budget')?$select=id,name,size,webUrl,parentReference,file,folder",
      });

      // 3. drive_get_metadata (by itemId + driveId and by path)
      const metaById = await client.callTool({
        name: 'drive_get_metadata',
        arguments: { itemId: 'item-1', driveId: 'drive-1' },
      });
      expect(metaById.isError).toBeFalsy();
      expect(parseJsonToolText(metaById)).toEqual({ path: '/drives/drive-1/items/item-1' });

      const metaByPath = await client.callTool({
        name: 'drive_get_metadata',
        arguments: { path: 'Finance/budget.xlsx' },
      });
      expect(metaByPath.isError).toBeFalsy();
      expect(parseJsonToolText(metaByPath)).toEqual({ path: '/me/drive/root:/Finance/budget.xlsx:' });

      // 4. excel_list_worksheets
      const sheetsResult = await client.callTool({
        name: 'excel_list_worksheets',
        arguments: { itemId: 'item-1', driveId: 'drive-1' },
      });
      expect(sheetsResult.isError).toBeFalsy();
      expect(parseJsonToolText(sheetsResult)).toEqual({
        path: '/drives/drive-1/items/item-1/workbook/worksheets',
      });

      // 5. excel_list_tables
      const tablesResult = await client.callTool({
        name: 'excel_list_tables',
        arguments: { itemId: 'item-1', sheet: 'Sheet 1', driveId: 'drive-1' },
      });
      expect(tablesResult.isError).toBeFalsy();
      expect(parseJsonToolText(tablesResult)).toEqual({
        path: '/drives/drive-1/items/item-1/workbook/worksheets/Sheet%201/tables',
      });

      // 6. excel_read_range
      const rangeResult = await client.callTool({
        name: 'excel_read_range',
        arguments: { itemId: 'item-1', sheet: 'Sheet 1', address: 'A1:B2' },
      });
      expect(rangeResult.isError).toBeFalsy();
      expect(parseJsonToolText(rangeResult)).toEqual({
        path: "/me/drive/items/item-1/workbook/worksheets/Sheet%201/range(address='A1%3AB2')",
      });

      // 7. word_read_document
      const readWordResult = await client.callTool({
        name: 'word_read_document',
        arguments: { itemId: 'doc-1', driveId: 'drive-1' },
      });
      expect(readWordResult.isError).toBeFalsy();
      expect(parseJsonToolText(readWordResult)).toEqual(sampleWordDoc);
      expect(deps.readWord).toHaveBeenCalledWith(
        expect.objectContaining({ clientId: 'test-client-id', allowInteractive: false }),
        { itemId: 'doc-1', driveId: 'drive-1' },
      );

      // 8. drive_export_pdf
      const pdfResult = await client.callTool({
        name: 'drive_export_pdf',
        arguments: { itemId: 'doc-1', driveId: 'drive-1', outputPath: '/tmp/exported.pdf' },
      });
      expect(pdfResult.isError).toBeFalsy();
      expect(parseJsonToolText(pdfResult)).toEqual(samplePdfResult);
      expect(deps.exportPdf).toHaveBeenCalledWith(
        expect.objectContaining({ clientId: 'test-client-id', allowInteractive: false }),
        { itemId: 'doc-1', driveId: 'drive-1', outputPath: '/tmp/exported.pdf' },
      );

      // 9. excel_patch_range
      const patchResult = await client.callTool({
        name: 'excel_patch_range',
        arguments: {
          itemId: 'item-1',
          driveId: 'drive-1',
          sheet: 'Sheet 1',
          address: 'A1:B1',
          values: [['North', 42]],
          backupDir: '/safe/backups',
        },
      });
      expect(patchResult.isError).toBeFalsy();
      expect(parseJsonToolText(patchResult)).toMatchObject({
        backup: sampleBackup,
        patch: { transport: 'confirmed', verificationMatched: true },
      });
      expect(deps.patchRange).toHaveBeenCalledWith(
        expect.objectContaining({ clientId: 'test-client-id', allowInteractive: false }),
        {
          _: ['patch-range'],
          item_id: 'item-1',
          drive_id: 'drive-1',
          sheet: 'Sheet 1',
          address: 'A1:B1',
          values_json: '[["North",42]]',
          backup_dir: '/safe/backups',
        },
      );

      // 10. word_edit_document
      const editWordResult = await client.callTool({
        name: 'word_edit_document',
        arguments: {
          itemId: 'doc-1',
          driveId: 'drive-1',
          requiredETag: '"etag-word-1"',
          edits: [{ op: 'replace_text', paragraphIndex: 0, find: 'world', replace: 'MCP' }],
          backupDir: '/safe/backups',
        },
      });
      expect(editWordResult.isError).toBeFalsy();
      expect(parseJsonToolText(editWordResult)).toEqual(sampleWordEditResult);
      expect(deps.editWord).toHaveBeenCalledWith(
        expect.objectContaining({ clientId: 'test-client-id', allowInteractive: false }),
        {
          itemId: 'doc-1',
          driveId: 'drive-1',
          requiredETag: '"etag-word-1"',
          edits: [{ op: 'replace_text', paragraphIndex: 0, find: 'world', replace: 'MCP' }],
          backupDir: '/safe/backups',
        },
      );

      // 11. word_create_document
      const createWordResult = await client.callTool({
        name: 'word_create_document',
        arguments: {
          path: 'Reports/summary.docx',
          driveId: 'drive-1',
          title: 'Weekly Summary',
          metadata: [{ label: 'Author', value: 'Team' }],
          sections: [{ heading: 'Highlights', paragraphs: ['All checks passed.'] }],
        },
      });
      expect(createWordResult.isError).toBeFalsy();
      expect(parseJsonToolText(createWordResult)).toEqual(sampleVerifiedItem);
      expect(deps.createWord).toHaveBeenCalledWith(
        expect.objectContaining({ clientId: 'test-client-id', allowInteractive: false }),
        {
          model: {
            schemaVersion: 1,
            title: 'Weekly Summary',
            metadata: [{ label: 'Author', value: 'Team' }],
            sections: [{ heading: 'Highlights', paragraphs: ['All checks passed.'] }],
          },
          path: 'Reports/summary.docx',
          driveId: 'drive-1',
        },
      );

      // 12. drive_upload_file
      const uploadFileResult = await client.callTool({
        name: 'drive_upload_file',
        arguments: {
          inputFile: '/private/transcript.vtt',
          path: 'Notes/transcript.vtt',
          driveId: 'drive-1',
        },
      });
      expect(uploadFileResult.isError).toBeFalsy();
      expect(parseJsonToolText(uploadFileResult)).toEqual(sampleVerifiedItem);
      expect(deps.uploadFile).toHaveBeenCalledWith(
        expect.objectContaining({ clientId: 'test-client-id', allowInteractive: false }),
        {
          inputFile: '/private/transcript.vtt',
          path: 'Notes/transcript.vtt',
          driveId: 'drive-1',
        },
      );

      expect(stdoutSpy).not.toHaveBeenCalled();
      expect(consoleLogSpy).not.toHaveBeenCalled();
    } finally {
      await close();
    }
  });
});

describe('MCP server error handling', () => {
  it('validates drive_get_metadata selector combinations', async () => {
    const deps = createMockDependencies();
    const { client, close } = await connectTestClient({ readOnly: false, dependencies: deps });

    try {
      const both = await client.callTool({
        name: 'drive_get_metadata',
        arguments: { itemId: 'item-1', path: 'a.xlsx' },
      });
      expect(both.isError).toBe(true);
      expect(parseJsonToolText(both)).toEqual({ error: 'Use exactly one of itemId or path' });

      const neither = await client.callTool({
        name: 'drive_get_metadata',
        arguments: {},
      });
      expect(neither.isError).toBe(true);
      expect(parseJsonToolText(neither)).toEqual({ error: 'Provide exactly one of itemId or path' });

      const driveWithoutItem = await client.callTool({
        name: 'drive_get_metadata',
        arguments: { driveId: 'drive-1', path: 'a.xlsx' },
      });
      expect(driveWithoutItem.isError).toBe(true);
      expect(parseJsonToolText(driveWithoutItem)).toEqual({ error: 'driveId requires itemId' });
    } finally {
      await close();
    }
  });

  it('validates excel_patch_range requires exactly one of values or formulas', async () => {
    const deps = createMockDependencies();
    const { client, close } = await connectTestClient({ readOnly: false, dependencies: deps });

    try {
      const both = await client.callTool({
        name: 'excel_patch_range',
        arguments: {
          itemId: 'item-1',
          sheet: 'Sheet 1',
          address: 'A1',
          values: [[1]],
          formulas: [['=1']],
        },
      });
      expect(both.isError).toBe(true);
      expect(parseJsonToolText(both)).toEqual({ error: 'Provide exactly one of values or formulas' });

      const neither = await client.callTool({
        name: 'excel_patch_range',
        arguments: {
          itemId: 'item-1',
          sheet: 'Sheet 1',
          address: 'A1',
        },
      });
      expect(neither.isError).toBe(true);
      expect(parseJsonToolText(neither)).toEqual({ error: 'Provide exactly one of values or formulas' });
    } finally {
      await close();
    }
  });

  it('surfaces WordETagConflictError with code ETAG_CONFLICT and backupPath', async () => {
    const deps = createMockDependencies();
    deps.editWord = vi.fn(async () => {
      throw new WordETagConflictError('Word document was modified remotely (HTTP 412)', '/safe/backups/doc.docx');
    });
    const { client, close } = await connectTestClient({ readOnly: false, dependencies: deps });

    try {
      const result = await client.callTool({
        name: 'word_edit_document',
        arguments: {
          itemId: 'doc-1',
          requiredETag: '"stale-etag"',
          edits: [{ op: 'replace_paragraph', paragraphIndex: 0, newText: 'Updated' }],
        },
      });
      expect(result.isError).toBe(true);
      expect(parseJsonToolText(result)).toEqual({
        error: 'Word document was modified remotely (HTTP 412)',
        code: 'ETAG_CONFLICT',
        backupPath: '/safe/backups/doc.docx',
      });
    } finally {
      await close();
    }
  });

  it('returns isError with actionable login guidance when clientId is missing without crashing', async () => {
    const originalExcelClientId = process.env.EXCEL_GRAPH_CLIENT_ID;
    const originalMicrosoftClientId = process.env.MICROSOFT_CLIENT_ID;
    delete process.env.EXCEL_GRAPH_CLIENT_ID;
    delete process.env.MICROSOFT_CLIENT_ID;

    const server = createMcpServer({ readOnly: false });
    const client = new Client({ name: 'test-client', version: '0.1.0' });
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();

    try {
      await Promise.all([
        server.connect(serverTransport),
        client.connect(clientTransport),
      ]);

      const { tools } = await client.listTools();
      expect(tools).toHaveLength(12);

      const result = await client.callTool({ name: 'drive_whoami', arguments: {} });
      expect(result.isError).toBe(true);
      const parsed = parseJsonToolText(result) as { error: string };
      expect(parsed.error).toContain('Missing Microsoft public client id');
      expect(parsed.error).toContain("Run 'excel-graph-safe-edit login' in a terminal first to authenticate.");
    } finally {
      if (originalExcelClientId !== undefined) process.env.EXCEL_GRAPH_CLIENT_ID = originalExcelClientId;
      if (originalMicrosoftClientId !== undefined) process.env.MICROSOFT_CLIENT_ID = originalMicrosoftClientId;
      await Promise.all([client.close(), server.close()]);
    }
  });

  it('appends login hint when noninteractive authentication fails', async () => {
    const deps = createMockDependencies();
    deps.graph = vi.fn(async () => {
      throw new Error('Noninteractive authentication failed');
    });
    const { client, close } = await connectTestClient({ readOnly: false, dependencies: deps });

    try {
      const result = await client.callTool({ name: 'drive_whoami', arguments: {} });
      expect(result.isError).toBe(true);
      const parsed = parseJsonToolText(result) as { error: string };
      expect(parsed.error).toContain('Noninteractive authentication failed');
      expect(parsed.error).toContain("Run 'excel-graph-safe-edit login' in a terminal first to authenticate.");
    } finally {
      await close();
    }
  });
});
