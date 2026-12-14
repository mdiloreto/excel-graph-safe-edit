#!/usr/bin/env node
import { realpathSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { parseArgs, type CliArgs } from './args.js';
import { startMcpStdioServer } from './mcp.js';

const ALLOWED_MCP_OPTIONS = new Set<keyof CliArgs>([
  'read_only',
  'client_id',
  'authority',
  'scope',
  'cache_key_file',
  'cache_path',
  'help',
]);

function usage(): void {
  console.log(`Usage: excel-graph-safe-edit-mcp [options]

Start the Excel Graph Safe Edit MCP stdio server for safe Excel, Word, and OneDrive/SharePoint operations.

Options:
  --read-only             Expose only read-only and local-export tools (or set EXCEL_GRAPH_READ_ONLY=1)
  --client-id <id>        Defaults to EXCEL_GRAPH_CLIENT_ID, then MICROSOFT_CLIENT_ID
  --authority <url>       Defaults to EXCEL_GRAPH_AUTHORITY or the consumers authority
  --scope <scope>         Repeatable; adds scopes while retaining all required defaults
  --cache-key-file <path> Use encrypted MSAL cache
  --cache-path <path>     Override encrypted MSAL cache path
  --help, -h              Show this help`);
}

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

export async function main(argv = process.argv.slice(2)): Promise<void> {
  const args = parseArgs(argv);
  if (args.help) {
    usage();
    return;
  }
  if (args._.length > 0) {
    throw new Error('excel-graph-safe-edit-mcp does not accept positional arguments');
  }
  for (const key of Object.keys(args) as Array<keyof CliArgs>) {
    if (key !== '_' && args[key] !== undefined && !ALLOWED_MCP_OPTIONS.has(key)) {
      throw new Error(`--${key.replaceAll('_', '-')} is not valid for excel-graph-safe-edit-mcp`);
    }
  }
  await startMcpStdioServer({
    ...(args.read_only ? { readOnly: true } : {}),
    authConfigOptions: {
      clientId: args.client_id,
      authority: args.authority,
      scopes: args.scope,
      cacheKeyFile: args.cache_key_file,
      cachePath: args.cache_path,
      allowInteractive: false,
    },
  });
}

function isMainModule(): boolean {
  if (!process.argv[1]) return false;
  try {
    return realpathSync(process.argv[1]) === fileURLToPath(import.meta.url);
  } catch {
    return false;
  }
}

if (isMainModule()) {
  main().catch((error: unknown) => {
    console.error(errorMessage(error));
    process.exitCode = 1;
  });
}
