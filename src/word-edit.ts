import { createHash } from 'node:crypto';
import { constants } from 'node:fs';
import { lstat, open, unlink, type FileHandle } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';
import { TextDecoder } from 'node:util';
import JSZip from 'jszip';
import { getAccessToken } from './auth.js';
import { downloadWordBackup, type BackupDownloadDependencies, type LocalBackup } from './backup.js';
import { type AuthConfig, GRAPH_BASE } from './config.js';
import {
  driveItemPathById,
  MAX_SAFE_UPLOAD_BYTES,
  serializeDriveTargetWrite,
  uploadBytesToSession,
  type DriveUploadDependencies,
} from './drive.js';
import {
  discardResponse,
  fetchWithDeadline,
  graphRequest,
  GraphRequestError,
  isAmbiguousWriteError,
  readBoundedResponse,
  resolveTransportDeadlines,
  type TransportDeadlines,
} from './graph.js';
import { readSecureLocalFile } from './local-file.js';
import { validateWordDocumentBytes } from './word.js';

const MAX_WORD_EDITS = 200;
const SIMPLE_UPLOAD_MAX_BYTES = 4 * 1024 * 1024;
const MAX_PDF_EXPORT_BYTES = 50 * 1024 * 1024;
const MAX_ITEM_ID_LENGTH = 1024;
const MAX_SEGMENT_LENGTH = 255;
const MAX_ETAG_LENGTH = 1024;
const MAX_WEB_URL_LENGTH = 4096;
const MAX_UPLOAD_URL_LENGTH = 8192;
const DOCX_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const WORD_ITEM_SELECT = '$select=id,name,size,eTag,webUrl,parentReference,file';
const PDF_SIGNATURE = Buffer.from('%PDF-', 'ascii');

const WORD_EDIT_TRANSPORT_DEADLINES: TransportDeadlines = {
  requestMilliseconds: 120_000,
  bodyMilliseconds: 120_000,
  cleanupMilliseconds: 1000,
};

const NON_TEXT_ELEMENT_NAMES = new Set([
  'w:drawing',
  'w:pict',
  'w:object',
  'w:footnoteReference',
  'w:endnoteReference',
  'w:commentRangeStart',
  'w:commentRangeEnd',
  'w:commentReference',
  'w:fldChar',
  'w:instrText',
  'w:hyperlink',
]);

const SKIPPED_TEXT_CONTAINERS = new Set([
  'w:drawing',
  'w:pict',
  'w:object',
  'w:del',
]);

export class WordETagConflictError extends Error {
  readonly backupPath?: string;

  constructor(message = 'Word document was modified remotely (ETag mismatch)', backupPath?: string) {
    super(message);
    this.name = 'WordETagConflictError';
    if (backupPath !== undefined) {
      this.backupPath = backupPath;
    }
  }
}

export type WordParagraphLocation =
  | 'body'
  | { kind: 'table-cell'; table: number; row: number; cell: number };

export interface WordOutlineParagraph {
  index: number;
  location: WordParagraphLocation;
  style?: string;
  isListItem: boolean;
  text: string;
  hasNonTextElements: boolean;
}

export interface WordDocumentOutline {
  paragraphCount: number;
  tableCount: number;
  paragraphs: WordOutlineParagraph[];
}

export type WordEditOperation =
  | {
      op: 'replace_paragraph';
      paragraphIndex: number;
      newText: string;
      allowReplacingNonText?: boolean;
    }
  | {
      op: 'replace_text';
      paragraphIndex: number;
      find: string;
      replace: string;
      replaceAllInParagraph?: boolean;
    };

export interface AppliedWordEdit {
  op: WordEditOperation['op'];
  paragraphIndex: number;
  previousText: string;
  newText: string;
  occurrencesReplaced?: number;
}

export interface RemoteWordDocument {
  id: string;
  name: string;
  size: number;
  eTag: string;
  webUrl?: string;
  driveId?: string;
  sha256: string;
  outline: WordDocumentOutline;
}

export interface SafeWordEditResult {
  id: string;
  name: string;
  size: number;
  webUrl?: string;
  driveId?: string;
  previousETag: string;
  eTag?: string;
  sha256: string;
  backup: LocalBackup;
  appliedEdits: AppliedWordEdit[];
  verified: true;
}

export interface PdfExportResult {
  path: string;
  bytes: number;
  sha256: string;
  itemId: string;
  driveId?: string;
}

export interface WordEditDependencies {
  graph: (config: AuthConfig, path: string, options?: RequestInit) => Promise<unknown>;
  token: (config: AuthConfig) => Promise<string>;
  fetch: (url: string, options?: RequestInit) => Promise<Response>;
  backup: typeof downloadWordBackup;
  sleep?: (milliseconds: number) => Promise<void>;
  deadlines?: Partial<TransportDeadlines>;
}

const defaultWordEditDependencies: WordEditDependencies = {
  graph: graphRequest,
  token: getAccessToken,
  fetch: (url, options) => fetch(url, options),
  backup: downloadWordBackup,
  sleep: (milliseconds) => new Promise((resolvePromise) => setTimeout(resolvePromise, milliseconds)),
};

function resolveWordDependencies(overrides?: Partial<WordEditDependencies>): WordEditDependencies {
  return {
    graph: overrides?.graph ?? defaultWordEditDependencies.graph,
    token: overrides?.token ?? defaultWordEditDependencies.token,
    fetch: overrides?.fetch ?? defaultWordEditDependencies.fetch,
    backup: overrides?.backup ?? defaultWordEditDependencies.backup,
    sleep: overrides?.sleep ?? defaultWordEditDependencies.sleep,
    deadlines: overrides?.deadlines,
  };
}

// ---------------------------------------------------------------------------
// XML safety & scanner helpers
// ---------------------------------------------------------------------------

function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

function codePointLength(value: string): number {
  return Array.from(value).length;
}

function hasInvalidXmlCharacter(value: string): boolean {
  return Array.from(value).some((character) => {
    const codePoint = character.codePointAt(0) ?? 0;
    return (codePoint < 0x20 && codePoint !== 0x09 && codePoint !== 0x0a && codePoint !== 0x0d)
      || codePoint === 0xfffe
      || codePoint === 0xffff;
  });
}

function assertSafeXmlString(value: unknown, context: string): string {
  if (typeof value !== 'string') throw new Error(`${context} must be a string`);
  if (!value.isWellFormed() || hasInvalidXmlCharacter(value)) {
    throw new Error(`${context} contains a character that cannot be represented safely in XML`);
  }
  return value;
}

function escapeXmlText(value: string): string {
  const entities: Record<string, string> = {
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;',
    "'": '&apos;',
  };
  return value.replace(/[&<>"']/gu, (character) => entities[character] ?? character);
}

function decodeXmlEntities(value: string): string {
  return value.replace(/&(?:amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);/gu, (entity) => {
    switch (entity) {
      case '&amp;': return '&';
      case '&lt;': return '<';
      case '&gt;': return '>';
      case '&quot;': return '"';
      case '&apos;': return "'";
      default: {
        const isHex = entity.startsWith('&#x');
        const digits = entity.slice(isHex ? 3 : 2, -1);
        const codePoint = Number.parseInt(digits, isHex ? 16 : 10);
        if (!Number.isSafeInteger(codePoint) || codePoint < 0 || codePoint > 0x10ffff || (codePoint >= 0xd800 && codePoint <= 0xdfff)) {
          return entity;
        }
        return String.fromCodePoint(codePoint);
      }
    }
  });
}

type XmlToken =
  | { kind: 'open'; name: string; start: number; end: number; raw: string }
  | { kind: 'self-closing'; name: string; start: number; end: number; raw: string }
  | { kind: 'close'; name: string; start: number; end: number; raw: string }
  | { kind: 'text'; start: number; end: number; raw: string }
  | { kind: 'other'; start: number; end: number };

function scanXmlTokens(xml: string): XmlToken[] {
  const tokens: XmlToken[] = [];
  const length = xml.length;
  let index = 0;

  while (index < length) {
    if (xml[index] !== '<') {
      const nextTag = xml.indexOf('<', index);
      const end = nextTag === -1 ? length : nextTag;
      tokens.push({ kind: 'text', start: index, end, raw: xml.slice(index, end) });
      index = end;
      continue;
    }

    if (xml.startsWith('<!--', index)) {
      const closeIndex = xml.indexOf('-->', index + 4);
      if (closeIndex === -1) throw new Error('Malformed XML: unterminated comment');
      const end = closeIndex + 3;
      tokens.push({ kind: 'other', start: index, end });
      index = end;
      continue;
    }

    if (xml.startsWith('<![CDATA[', index)) {
      const closeIndex = xml.indexOf(']]>', index + 9);
      if (closeIndex === -1) throw new Error('Malformed XML: unterminated CDATA section');
      const end = closeIndex + 3;
      tokens.push({ kind: 'other', start: index, end });
      index = end;
      continue;
    }

    if (xml.startsWith('<?', index)) {
      const closeIndex = xml.indexOf('?>', index + 2);
      if (closeIndex === -1) throw new Error('Malformed XML: unterminated processing instruction');
      const end = closeIndex + 2;
      tokens.push({ kind: 'other', start: index, end });
      index = end;
      continue;
    }

    if (xml.startsWith('<!', index)) {
      let cursor = index + 2;
      let quote: string | undefined;
      while (cursor < length) {
        const ch = xml[cursor];
        if (quote !== undefined) {
          if (ch === quote) quote = undefined;
        } else if (ch === '"' || ch === "'") {
          quote = ch;
        } else if (ch === '>') {
          break;
        }
        cursor += 1;
      }
      if (cursor >= length) throw new Error('Malformed XML: unterminated declaration');
      const end = cursor + 1;
      tokens.push({ kind: 'other', start: index, end });
      index = end;
      continue;
    }

    if (xml.startsWith('</', index)) {
      let cursor = index + 2;
      while (cursor < length && !/[\s>]/u.test(xml[cursor] ?? '')) cursor += 1;
      const name = xml.slice(index + 2, cursor);
      if (!name) throw new Error('Malformed XML: empty closing tag name');
      while (cursor < length && /\s/u.test(xml[cursor] ?? '')) cursor += 1;
      if (xml[cursor] !== '>') throw new Error(`Malformed XML: unterminated closing tag </${name}>`);
      const end = cursor + 1;
      tokens.push({ kind: 'close', name, start: index, end, raw: xml.slice(index, end) });
      index = end;
      continue;
    }

    // Opening or self-closing tag
    let nameEnd = index + 1;
    while (nameEnd < length && !/[\s/>]/u.test(xml[nameEnd] ?? '')) nameEnd += 1;
    const name = xml.slice(index + 1, nameEnd);
    if (!name) throw new Error('Malformed XML: empty opening tag name');

    let cursor = nameEnd;
    let quote: string | undefined;
    while (cursor < length) {
      const ch = xml[cursor];
      if (quote !== undefined) {
        if (ch === quote) quote = undefined;
      } else if (ch === '"' || ch === "'") {
        quote = ch;
      } else if (ch === '>') {
        break;
      }
      cursor += 1;
    }
    if (cursor >= length) throw new Error(`Malformed XML: unterminated tag <${name}>`);
    const selfClosing = cursor > index + 1 && xml[cursor - 1] === '/';
    const end = cursor + 1;
    tokens.push({
      kind: selfClosing ? 'self-closing' : 'open',
      name,
      start: index,
      end,
      raw: xml.slice(index, end),
    });
    index = end;
  }

  return tokens;
}

function extractXmlAttribute(tagRaw: string, attributeName: string): string | undefined {
  const escaped = attributeName.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&');
  const pattern = new RegExp(`(?:^|\\s)${escaped}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, 'u');
  const match = pattern.exec(tagRaw);
  if (!match) return undefined;
  const rawValue = match[1] ?? match[2] ?? '';
  return decodeXmlEntities(rawValue);
}

// ---------------------------------------------------------------------------
// Paragraph & document structure parsing
// ---------------------------------------------------------------------------

interface ParagraphSpan {
  location: WordParagraphLocation;
  start: number;
  end: number;
}

interface TextSegment {
  kind: 't' | 'tab' | 'br' | 'cr';
  text: string;
  offsetInParagraph: number;
  start: number;
  end: number;
}

interface ParsedParagraph {
  openTagRaw: string;
  isSelfClosing: boolean;
  pPrRaw?: string;
  firstRPrRaw?: string;
  style?: string;
  isListItem: boolean;
  hasNonTextElements: boolean;
  segments: TextSegment[];
  text: string;
}

function parseBodyParagraphSpans(documentXml: string): { spans: ParagraphSpan[]; tableCount: number } {
  const tokens = scanXmlTokens(documentXml);
  let bodyDepth = 0;
  let foundBody = false;
  let tableCount = 0;
  const tableStack: Array<{ table: number; row: number; cell: number }> = [];
  const spans: ParagraphSpan[] = [];
  let paragraphDepth = 0;
  let currentParagraphStart = -1;
  let currentParagraphLocation: WordParagraphLocation = 'body';

  const currentLocation = (): WordParagraphLocation => {
    const activeTable = tableStack.at(-1);
    if (!activeTable || activeTable.row < 0 || activeTable.cell < 0) return 'body';
    return { kind: 'table-cell', table: activeTable.table, row: activeTable.row, cell: activeTable.cell };
  };

  for (const token of tokens) {
    if (token.kind === 'open' && token.name === 'w:body') {
      bodyDepth += 1;
      foundBody = true;
      continue;
    }
    if (token.kind === 'close' && token.name === 'w:body') {
      if (bodyDepth > 0) bodyDepth -= 1;
      continue;
    }
    if (bodyDepth === 0) continue;

    if (paragraphDepth > 0) {
      if (token.kind === 'open' && token.name === 'w:p') {
        paragraphDepth += 1;
      } else if (token.kind === 'close' && token.name === 'w:p') {
        paragraphDepth -= 1;
        if (paragraphDepth === 0) {
          spans.push({
            location: currentParagraphLocation,
            start: currentParagraphStart,
            end: token.end,
          });
          currentParagraphStart = -1;
        }
      }
      continue;
    }

    if (token.kind === 'open') {
      if (token.name === 'w:tbl') {
        tableStack.push({ table: tableCount, row: -1, cell: -1 });
        tableCount += 1;
      } else if (token.name === 'w:tr') {
        const activeTable = tableStack.at(-1);
        if (activeTable) {
          activeTable.row += 1;
          activeTable.cell = -1;
        }
      } else if (token.name === 'w:tc') {
        const activeTable = tableStack.at(-1);
        if (activeTable) {
          activeTable.cell += 1;
        }
      } else if (token.name === 'w:p') {
        paragraphDepth = 1;
        currentParagraphStart = token.start;
        currentParagraphLocation = currentLocation();
      }
    } else if (token.kind === 'self-closing') {
      if (token.name === 'w:p') {
        spans.push({
          location: currentLocation(),
          start: token.start,
          end: token.end,
        });
      }
    } else if (token.kind === 'close') {
      if (token.name === 'w:tbl') {
        tableStack.pop();
      }
    }
  }

  if (!foundBody) throw new Error('Word document XML is missing <w:body>');
  if (bodyDepth !== 0) throw new Error('Malformed Word document XML: unclosed <w:body>');
  if (paragraphDepth !== 0) throw new Error('Malformed Word document XML: unclosed <w:p>');

  return { spans, tableCount };
}

function parseSingleParagraph(paragraphXml: string): ParsedParagraph {
  const tokens = scanXmlTokens(paragraphXml);
  const first = tokens[0];
  if (!first || (first.kind !== 'open' && first.kind !== 'self-closing') || first.name !== 'w:p') {
    throw new Error('Malformed paragraph XML: expected <w:p>');
  }

  if (first.kind === 'self-closing') {
    return {
      openTagRaw: first.raw,
      isSelfClosing: true,
      isListItem: false,
      hasNonTextElements: false,
      segments: [],
      text: '',
    };
  }

  let pPrRaw: string | undefined;
  let firstRPrRaw: string | undefined;
  let style: string | undefined;
  let isListItem = false;
  let hasNonTextElements = false;
  const segments: TextSegment[] = [];

  let depth = 1; // 1 = directly inside outer <w:p>
  let pPrStart = -1;
  let inPPr = false;
  let seenFirstRun = false;
  let inFirstRun = false;
  let firstRunDepth = -1;
  let rPrStart = -1;
  let inFirstRPr = false;
  let inAnyRPr = false;
  let rPrDepth = -1;
  let skipDepth = 0;

  let activeTStart = -1;
  let activeTTextParts: string[] = [];
  let activeSpecialStart = -1;
  let activeSpecialKind: 'tab' | 'br' | 'cr' | undefined;
  let textOffset = 0;

  for (let i = 1; i < tokens.length; i += 1) {
    const token = tokens[i];
    if (!token) continue;

    if (token.kind === 'text') {
      if (activeTStart !== -1) {
        activeTTextParts.push(token.raw);
      }
      continue;
    }

    if (token.kind === 'other') continue;

    if (token.kind === 'open') {
      if (NON_TEXT_ELEMENT_NAMES.has(token.name)) {
        hasNonTextElements = true;
      }

      if (depth === 1 && token.name === 'w:pPr' && pPrRaw === undefined) {
        inPPr = true;
        pPrStart = token.start;
      } else if (inPPr) {
        if (token.name === 'w:pStyle' && style === undefined) {
          style = extractXmlAttribute(token.raw, 'w:val');
        } else if (token.name === 'w:numPr') {
          isListItem = true;
        }
      }

      if (skipDepth > 0) {
        skipDepth += 1;
        depth += 1;
        continue;
      }

      if (SKIPPED_TEXT_CONTAINERS.has(token.name) || token.name === 'w:p') {
        skipDepth = 1;
        depth += 1;
        continue;
      }

      if (!inPPr) {
        if (token.name === 'w:r' && !seenFirstRun) {
          seenFirstRun = true;
          inFirstRun = true;
          firstRunDepth = depth + 1;
        } else if (token.name === 'w:rPr') {
          if (!inAnyRPr) {
            inAnyRPr = true;
            rPrDepth = depth + 1;
          }
          if (inFirstRun && depth === firstRunDepth && firstRPrRaw === undefined) {
            inFirstRPr = true;
            rPrStart = token.start;
          }
        } else if (!inAnyRPr) {
          if (token.name === 'w:t') {
            activeTStart = token.start;
            activeTTextParts = [];
          } else if (token.name === 'w:tab' || token.name === 'w:br' || token.name === 'w:cr') {
            activeSpecialStart = token.start;
            activeSpecialKind = token.name === 'w:tab' ? 'tab' : token.name === 'w:br' ? 'br' : 'cr';
          }
        }
      }

      depth += 1;
      continue;
    }

    if (token.kind === 'self-closing') {
      if (NON_TEXT_ELEMENT_NAMES.has(token.name)) {
        hasNonTextElements = true;
      }

      if (depth === 1 && token.name === 'w:pPr' && pPrRaw === undefined) {
        pPrRaw = token.raw;
        continue;
      }

      if (inPPr) {
        if (token.name === 'w:pStyle' && style === undefined) {
          style = extractXmlAttribute(token.raw, 'w:val');
        } else if (token.name === 'w:numPr') {
          isListItem = true;
        }
        continue;
      }

      if (skipDepth > 0) continue;

      if (token.name === 'w:r' && !seenFirstRun) {
        seenFirstRun = true;
        continue;
      }

      if (token.name === 'w:rPr' && inFirstRun && depth === firstRunDepth && firstRPrRaw === undefined) {
        firstRPrRaw = token.raw;
        continue;
      }

      if (!inAnyRPr) {
        if (token.name === 'w:t') {
          segments.push({
            kind: 't',
            text: '',
            offsetInParagraph: textOffset,
            start: token.start,
            end: token.end,
          });
        } else if (token.name === 'w:tab') {
          segments.push({
            kind: 'tab',
            text: '\t',
            offsetInParagraph: textOffset,
            start: token.start,
            end: token.end,
          });
          textOffset += 1;
        } else if (token.name === 'w:br') {
          segments.push({
            kind: 'br',
            text: '\n',
            offsetInParagraph: textOffset,
            start: token.start,
            end: token.end,
          });
          textOffset += 1;
        } else if (token.name === 'w:cr') {
          segments.push({
            kind: 'cr',
            text: '\n',
            offsetInParagraph: textOffset,
            start: token.start,
            end: token.end,
          });
          textOffset += 1;
        }
      }
      continue;
    }

    // Closing tag
    if (skipDepth > 0) {
      skipDepth -= 1;
      depth -= 1;
      continue;
    }

    if (token.name === 'w:t' && activeTStart !== -1) {
      const decoded = decodeXmlEntities(activeTTextParts.join(''));
      segments.push({
        kind: 't',
        text: decoded,
        offsetInParagraph: textOffset,
        start: activeTStart,
        end: token.end,
      });
      textOffset += decoded.length;
      activeTStart = -1;
      activeTTextParts = [];
    } else if (
      activeSpecialStart !== -1
      && activeSpecialKind !== undefined
      && token.name === `w:${activeSpecialKind}`
    ) {
      const specialText = activeSpecialKind === 'tab' ? '\t' : '\n';
      segments.push({
        kind: activeSpecialKind,
        text: specialText,
        offsetInParagraph: textOffset,
        start: activeSpecialStart,
        end: token.end,
      });
      textOffset += 1;
      activeSpecialStart = -1;
      activeSpecialKind = undefined;
    }

    if (inFirstRPr && token.name === 'w:rPr' && depth === firstRunDepth + 1) {
      firstRPrRaw = paragraphXml.slice(rPrStart, token.end);
      inFirstRPr = false;
    }
    if (inAnyRPr && token.name === 'w:rPr' && depth === rPrDepth) {
      inAnyRPr = false;
      rPrDepth = -1;
    }
    if (inFirstRun && token.name === 'w:r' && depth === firstRunDepth) {
      inFirstRun = false;
      firstRunDepth = -1;
    }
    if (inPPr && token.name === 'w:pPr' && depth === 2) {
      pPrRaw = paragraphXml.slice(pPrStart, token.end);
      inPPr = false;
    }

    depth -= 1;
  }

  return {
    openTagRaw: first.raw,
    isSelfClosing: false,
    ...(pPrRaw !== undefined ? { pPrRaw } : {}),
    ...(firstRPrRaw !== undefined ? { firstRPrRaw } : {}),
    ...(style !== undefined ? { style } : {}),
    isListItem,
    hasNonTextElements,
    segments,
    text: segments.map((segment) => segment.text).join(''),
  };
}

function formatRunTextContent(value: string): string {
  if (value.length === 0) return '<w:t></w:t>';
  const parts = value.split(/(\r\n|\r|\n|\t)/u);
  const xmlParts: string[] = [];
  for (const part of parts) {
    if (part.length === 0) continue;
    if (part === '\r\n' || part === '\r' || part === '\n') {
      xmlParts.push('<w:br/>');
    } else if (part === '\t') {
      xmlParts.push('<w:tab/>');
    } else {
      xmlParts.push(`<w:t xml:space="preserve">${escapeXmlText(part)}</w:t>`);
    }
  }
  return xmlParts.join('');
}

function applyReplaceParagraph(
  parsed: ParsedParagraph,
  paragraphIndex: number,
  newText: string,
  allowReplacingNonText?: boolean,
): { paragraphXml: string; applied: AppliedWordEdit } {
  if (parsed.hasNonTextElements && allowReplacingNonText !== true) {
    throw new Error(
      `Refusing to replace paragraph ${paragraphIndex} because it contains non-text elements (images, hyperlinks, comments, fields, or footnotes); pass allowReplacingNonText: true to override`,
    );
  }
  const openTag = parsed.isSelfClosing
    ? `${parsed.openTagRaw.slice(0, -2).trimEnd()}>`
    : parsed.openTagRaw;
  const pPr = parsed.pPrRaw ?? '';
  const runXml = newText.length > 0
    ? `<w:r>${parsed.firstRPrRaw ?? ''}${formatRunTextContent(newText)}</w:r>`
    : '';
  const paragraphXml = `${openTag}${pPr}${runXml}</w:p>`;
  return {
    paragraphXml,
    applied: {
      op: 'replace_paragraph',
      paragraphIndex,
      previousText: parsed.text,
      newText,
    },
  };
}

function applyReplaceText(
  paragraphXml: string,
  parsed: ParsedParagraph,
  paragraphIndex: number,
  find: string,
  replace: string,
  replaceAllInParagraph?: boolean,
): { paragraphXml: string; applied: AppliedWordEdit } {
  if (find.length === 0) {
    throw new Error(`replace_text edit for paragraph ${paragraphIndex} requires a non-empty find string`);
  }

  const matches: Array<{ start: number; end: number }> = [];
  let searchFrom = 0;
  while (searchFrom <= parsed.text.length - find.length) {
    const foundIndex = parsed.text.indexOf(find, searchFrom);
    if (foundIndex === -1) break;
    matches.push({ start: foundIndex, end: foundIndex + find.length });
    searchFrom = foundIndex + find.length;
  }

  if (matches.length === 0) {
    throw new Error(`Text to replace was not found in paragraph ${paragraphIndex}`);
  }
  if (matches.length > 1 && replaceAllInParagraph !== true) {
    throw new Error(
      `Multiple matches (${matches.length}) found in paragraph ${paragraphIndex}; set replaceAllInParagraph: true to replace all occurrences`,
    );
  }

  const splices: Array<{ start: number; end: number; replacement: string }> = [];

  for (const segment of parsed.segments) {
    const segStart = segment.offsetInParagraph;
    const segEnd = segStart + segment.text.length;
    const overlapping = matches.filter((match) => match.start < segEnd && match.end > segStart);
    if (overlapping.length === 0) continue;

    if (segment.kind === 't') {
      let cursor = 0;
      const chunks: string[] = [];
      for (const match of overlapping) {
        if (match.start < segStart) {
          cursor = Math.min(segment.text.length, match.end - segStart);
        } else {
          const localStart = match.start - segStart;
          const localEnd = Math.min(segment.text.length, match.end - segStart);
          if (localStart > cursor) {
            chunks.push(segment.text.slice(cursor, localStart));
          }
          chunks.push(replace);
          cursor = localEnd;
        }
      }
      if (cursor < segment.text.length) {
        chunks.push(segment.text.slice(cursor));
      }
      const nextSegmentText = chunks.join('');
      splices.push({
        start: segment.start,
        end: segment.end,
        replacement: formatRunTextContent(nextSegmentText),
      });
    } else {
      const match = overlapping[0];
      if (match && match.start === segStart) {
        splices.push({
          start: segment.start,
          end: segment.end,
          replacement: replace.length > 0 ? formatRunTextContent(replace) : '',
        });
      } else {
        splices.push({
          start: segment.start,
          end: segment.end,
          replacement: '',
        });
      }
    }
  }

  splices.sort((left, right) => right.start - left.start);
  let patched = paragraphXml;
  for (const splice of splices) {
    patched = patched.slice(0, splice.start) + splice.replacement + patched.slice(splice.end);
  }

  const reparsed = parseSingleParagraph(patched);
  return {
    paragraphXml: patched,
    applied: {
      op: 'replace_text',
      paragraphIndex,
      previousText: parsed.text,
      newText: reparsed.text,
      occurrencesReplaced: matches.length,
    },
  };
}

// ---------------------------------------------------------------------------
// Public pure OOXML helpers
// ---------------------------------------------------------------------------

export async function extractWordOutline(docxBytes: Uint8Array): Promise<WordDocumentOutline> {
  await validateWordDocumentBytes(docxBytes);
  const zip = await JSZip.loadAsync(docxBytes, { checkCRC32: true, createFolders: false });
  const documentEntry = zip.file('word/document.xml');
  if (!documentEntry) throw new Error('DOCX archive is missing word/document.xml');
  const rawBytes = await documentEntry.async('nodebuffer');
  let documentXml: string;
  try {
    documentXml = new TextDecoder('utf-8', { fatal: true }).decode(rawBytes);
  } catch {
    throw new Error('word/document.xml must contain valid UTF-8');
  }

  const { spans, tableCount } = parseBodyParagraphSpans(documentXml);
  const paragraphs: WordOutlineParagraph[] = spans.map((span, index) => {
    const parsed = parseSingleParagraph(documentXml.slice(span.start, span.end));
    return {
      index,
      location: span.location,
      ...(parsed.style !== undefined ? { style: parsed.style } : {}),
      isListItem: parsed.isListItem,
      text: parsed.text,
      hasNonTextElements: parsed.hasNonTextElements,
    };
  });

  return {
    paragraphCount: paragraphs.length,
    tableCount,
    paragraphs,
  };
}

function validateEditsList(edits: readonly WordEditOperation[]): void {
  if (!Array.isArray(edits) || edits.length === 0 || edits.length > MAX_WORD_EDITS) {
    throw new Error(`Word edits must contain 1 through ${MAX_WORD_EDITS} operations`);
  }
  for (let index = 0; index < edits.length; index += 1) {
    const edit = edits[index];
    if (!isRecord(edit)) throw new Error(`Word edit[${index}] must be an object`);
    if (!Number.isSafeInteger(edit.paragraphIndex) || (edit.paragraphIndex as number) < 0) {
      throw new Error(`Word edit[${index}].paragraphIndex must be a non-negative integer`);
    }
    if (edit.op === 'replace_paragraph') {
      assertSafeXmlString(edit.newText, `Word edit[${index}].newText`);
    } else if (edit.op === 'replace_text') {
      const find = assertSafeXmlString(edit.find, `Word edit[${index}].find`);
      if (find.length === 0) throw new Error(`Word edit[${index}].find must not be empty`);
      assertSafeXmlString(edit.replace, `Word edit[${index}].replace`);
    } else {
      throw new Error(`Word edit[${index}].op must be "replace_paragraph" or "replace_text"`);
    }
  }
}

export function applyWordXmlEdits(
  documentXml: string,
  edits: readonly WordEditOperation[],
): { xml: string; applied: AppliedWordEdit[] } {
  validateEditsList(edits);
  const { spans } = parseBodyParagraphSpans(documentXml);
  let xml = documentXml;
  const applied: AppliedWordEdit[] = [];

  for (const edit of edits) {
    if (edit.paragraphIndex < 0 || edit.paragraphIndex >= spans.length) {
      throw new Error(
        `Paragraph index ${edit.paragraphIndex} is out of range (document has ${spans.length} paragraphs)`,
      );
    }
    const span = spans[edit.paragraphIndex];
    if (!span) {
      throw new Error(`Paragraph index ${edit.paragraphIndex} is out of range`);
    }
    const currentXml = xml.slice(span.start, span.end);
    const parsed = parseSingleParagraph(currentXml);

    const outcome = edit.op === 'replace_paragraph'
      ? applyReplaceParagraph(parsed, edit.paragraphIndex, edit.newText, edit.allowReplacingNonText)
      : applyReplaceText(currentXml, parsed, edit.paragraphIndex, edit.find, edit.replace, edit.replaceAllInParagraph);

    const delta = outcome.paragraphXml.length - (span.end - span.start);
    xml = xml.slice(0, span.start) + outcome.paragraphXml + xml.slice(span.end);
    span.end = span.start + outcome.paragraphXml.length;
    for (let next = edit.paragraphIndex + 1; next < spans.length; next += 1) {
      const subsequent = spans[next];
      if (subsequent) {
        subsequent.start += delta;
        subsequent.end += delta;
      }
    }
    applied.push(outcome.applied);
  }

  return { xml, applied };
}

export async function patchWordDocumentBytes(
  docxBytes: Uint8Array,
  edits: readonly WordEditOperation[],
): Promise<{ bytes: Buffer; sha256: string; size: number; applied: AppliedWordEdit[] }> {
  validateEditsList(edits);
  await validateWordDocumentBytes(docxBytes);
  const zip = await JSZip.loadAsync(docxBytes, { checkCRC32: true, createFolders: false });
  const documentEntry = zip.file('word/document.xml');
  if (!documentEntry) throw new Error('DOCX archive is missing word/document.xml');
  const rawXmlBytes = await documentEntry.async('nodebuffer');
  let documentXml: string;
  try {
    documentXml = new TextDecoder('utf-8', { fatal: true }).decode(rawXmlBytes);
  } catch {
    throw new Error('word/document.xml must contain valid UTF-8');
  }

  const { xml: patchedXml, applied } = applyWordXmlEdits(documentXml, edits);
  zip.file('word/document.xml', Buffer.from(patchedXml, 'utf8'));

  const bytes = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
  const validation = await validateWordDocumentBytes(bytes);
  return {
    bytes,
    sha256: validation.sha256,
    size: validation.bytes,
    applied,
  };
}

// ---------------------------------------------------------------------------
// Graph metadata & transport helpers
// ---------------------------------------------------------------------------

interface WordDriveItemMetadata {
  id: string;
  name: string;
  size?: number;
  eTag?: string;
  webUrl?: string;
  file?: Record<string, unknown>;
  folder?: Record<string, unknown>;
}

function boundedString(value: unknown, field: string, maximum: number): string {
  if (typeof value !== 'string' || value.length === 0 || codePointLength(value) > maximum) {
    throw new Error(`${field} must be a non-empty string of at most ${maximum} characters`);
  }
  if (!value.isWellFormed() || /\p{Cc}/u.test(value)) {
    throw new Error(`${field} must not contain invalid or control characters`);
  }
  return value;
}

function parseWordItemMetadata(value: unknown, context: string, requireETag: boolean): WordDriveItemMetadata {
  if (!isRecord(value)) throw new Error(`${context} response must be an object`);
  const id = boundedString(value.id, `${context} item id`, MAX_ITEM_ID_LENGTH);
  const name = boundedString(value.name, `${context} item name`, MAX_SEGMENT_LENGTH);

  if (value.folder !== undefined) {
    throw new Error(`${context} resolved to a folder instead of a file`);
  }
  if (!isRecord(value.file)) {
    throw new Error(`${context} did not resolve to a regular file`);
  }

  let size: number | undefined;
  if (value.size !== undefined) {
    if (!Number.isSafeInteger(value.size) || (value.size as number) < 0) {
      throw new Error(`${context} item size must be a safe nonnegative integer`);
    }
    size = value.size as number;
  }

  let eTag: string | undefined;
  if (value.eTag !== undefined) {
    eTag = boundedString(value.eTag, `${context} eTag`, MAX_ETAG_LENGTH);
  } else if (requireETag) {
    throw new Error(`${context} metadata did not include an eTag`);
  }

  let webUrl: string | undefined;
  if (value.webUrl !== undefined) {
    const candidate = boundedString(value.webUrl, `${context} web URL`, MAX_WEB_URL_LENGTH);
    const parsed = new URL(candidate);
    if (parsed.protocol !== 'https:' || parsed.username || parsed.password) {
      throw new Error(`${context} web URL must be HTTPS without credentials`);
    }
    webUrl = candidate;
  }

  return {
    id,
    name,
    ...(size !== undefined ? { size } : {}),
    ...(eTag !== undefined ? { eTag } : {}),
    ...(webUrl !== undefined ? { webUrl } : {}),
    file: value.file,
  };
}

function parseSessionUploadUrl(value: unknown): string {
  if (!isRecord(value)) throw new Error('Upload session response must be an object');
  const uploadUrl = boundedString(value.uploadUrl, 'Upload session URL', MAX_UPLOAD_URL_LENGTH);
  let parsed: URL;
  try {
    parsed = new URL(uploadUrl);
  } catch {
    throw new Error('Upload session URL must be a valid preauthenticated HTTPS URL');
  }
  if (parsed.protocol !== 'https:' || parsed.username || parsed.password || parsed.hash) {
    throw new Error('Upload session URL must be a preauthenticated HTTPS URL without credentials or a fragment');
  }
  return uploadUrl;
}

async function downloadItemContentBounded(
  config: AuthConfig,
  itemPath: string,
  maximumBytes: number,
  context: string,
  deps: WordEditDependencies,
  deadlines: TransportDeadlines,
  querySuffix = '',
): Promise<Buffer> {
  const token = await deps.token(config);
  const response = await fetchWithDeadline(
    deps.fetch,
    `${GRAPH_BASE}${itemPath}/content${querySuffix}`,
    { headers: { Authorization: `Bearer ${token}` } },
    `${context} request`,
    deadlines,
  );
  if (!response.ok) {
    await discardResponse(response, deadlines.cleanupMilliseconds);
    throw new GraphRequestError(`${context} failed with HTTP ${response.status}`, response.status);
  }
  return readBoundedResponse(response, maximumBytes, context, deadlines);
}

// ---------------------------------------------------------------------------
// Public Graph safe operations
// ---------------------------------------------------------------------------

export async function readRemoteWordDocument(
  config: AuthConfig,
  input: { itemId: string; driveId?: string },
  dependencies?: Partial<WordEditDependencies>,
): Promise<RemoteWordDocument> {
  const deps = resolveWordDependencies(dependencies);
  const deadlines = resolveTransportDeadlines(WORD_EDIT_TRANSPORT_DEADLINES, deps.deadlines);
  const itemPath = driveItemPathById(input.itemId, input.driveId);

  const rawMetadata = await deps.graph(config, `${itemPath}?${WORD_ITEM_SELECT}`);
  const metadata = parseWordItemMetadata(rawMetadata, 'Word document lookup', true);
  if (!metadata.eTag) throw new Error('Word document lookup metadata did not include an eTag');

  const bytes = await downloadItemContentBounded(
    config,
    itemPath,
    MAX_SAFE_UPLOAD_BYTES,
    'Word document download',
    deps,
    deadlines,
  );
  const validation = await validateWordDocumentBytes(bytes);
  const outline = await extractWordOutline(bytes);

  return {
    id: metadata.id,
    name: metadata.name,
    size: validation.bytes,
    eTag: metadata.eTag,
    ...(metadata.webUrl ? { webUrl: metadata.webUrl } : {}),
    ...(input.driveId ? { driveId: input.driveId } : {}),
    sha256: validation.sha256,
    outline,
  };
}

export async function safeEditRemoteWordDocument(
  config: AuthConfig,
  input: {
    itemId: string;
    driveId?: string;
    requiredETag: string;
    edits: readonly WordEditOperation[];
    backupDir?: string;
  },
  dependencies?: Partial<WordEditDependencies>,
): Promise<SafeWordEditResult> {
  const requiredETag = boundedString(input.requiredETag, 'requiredETag', MAX_ETAG_LENGTH);
  validateEditsList(input.edits);

  const deps = resolveWordDependencies(dependencies);
  const deadlines = resolveTransportDeadlines(WORD_EDIT_TRANSPORT_DEADLINES, deps.deadlines);
  const itemPath = driveItemPathById(input.itemId, input.driveId);
  const targetKey = `${input.driveId ?? 'me'}:${input.itemId}`;

  return serializeDriveTargetWrite(targetKey, async () => {
    // 1. Pre-flight ETag check BEFORE downloading or mutating
    const rawMetadata = await deps.graph(config, `${itemPath}?${WORD_ITEM_SELECT}`);
    const metadata = parseWordItemMetadata(rawMetadata, 'Word document pre-flight lookup', true);
    if (metadata.eTag !== requiredETag) {
      throw new WordETagConflictError(
        `Word document ETag mismatch before edit: expected ${requiredETag}, found ${metadata.eTag ?? 'none'}`,
      );
    }

    // 2. Download & create verified local DOCX backup
    const backupDeps: BackupDownloadDependencies = {
      metadata: (cfg, path) => deps.graph(cfg, path) as Promise<{ id: string; name?: string; webUrl?: string; eTag?: string }>,
      token: deps.token,
      fetch: deps.fetch,
      deadlines: deps.deadlines,
    };
    const backup = await deps.backup(config, input.itemId, input.backupDir, input.driveId, backupDeps);
    if (backup.item.eTag !== undefined && backup.item.eTag !== requiredETag) {
      throw new WordETagConflictError(
        `Word document ETag changed during backup: expected ${requiredETag}, found ${backup.item.eTag}. Local backup preserved at ${backup.path}`,
        backup.path,
      );
    }

    // 3. Read backed-up local bytes & patch DOCX
    const backupBytes = await readSecureLocalFile(backup.path, MAX_SAFE_UPLOAD_BYTES);
    const localBackupSha = createHash('sha256').update(backupBytes).digest('hex');
    if (localBackupSha !== backup.sha256) {
      throw new Error(`Local backup integrity check failed for ${backup.path}`);
    }
    const patched = await patchWordDocumentBytes(backupBytes, input.edits);

    const verifyRemoteMatchesPatched = async (): Promise<{
      matched: boolean;
      updatedMetadata?: WordDriveItemMetadata;
    }> => {
      const downloaded = await downloadItemContentBounded(
        config,
        itemPath,
        MAX_SAFE_UPLOAD_BYTES,
        'Word document verification download',
        deps,
        deadlines,
      );
      const remoteSha = createHash('sha256').update(downloaded).digest('hex');
      if (remoteSha !== patched.sha256 || !downloaded.equals(patched.bytes)) {
        return { matched: false };
      }
      const postMetadata = parseWordItemMetadata(
        await deps.graph(config, `${itemPath}?${WORD_ITEM_SELECT}`),
        'Word document post-edit lookup',
        false,
      );
      return { matched: true, updatedMetadata: postMetadata };
    };

    // 4. Upload patched bytes with If-Match optimistic concurrency
    let reconciledMetadata: WordDriveItemMetadata | undefined;
    if (patched.bytes.length <= SIMPLE_UPLOAD_MAX_BYTES) {
      try {
        const token = await deps.token(config);
        const response = await fetchWithDeadline(
          deps.fetch,
          `${GRAPH_BASE}${itemPath}/content`,
          {
            method: 'PUT',
            headers: {
              Authorization: `Bearer ${token}`,
              'Content-Type': DOCX_CONTENT_TYPE,
              'If-Match': requiredETag,
            },
            body: new Uint8Array(patched.bytes),
          },
          'Word document upload request',
          deadlines,
        );
        if (response.status === 412) {
          await discardResponse(response, deadlines.cleanupMilliseconds);
          throw new WordETagConflictError(
            `Word document was modified remotely before upload (HTTP 412). Local backup preserved at ${backup.path}`,
            backup.path,
          );
        }
        if (!response.ok) {
          await discardResponse(response, deadlines.cleanupMilliseconds);
          throw new GraphRequestError(`Word document upload failed with HTTP ${response.status}`, response.status);
        }
        await discardResponse(response, deadlines.cleanupMilliseconds);
      } catch (error) {
        if (error instanceof WordETagConflictError) throw error;
        if (isAmbiguousWriteError(error)) {
          const reconciled = await verifyRemoteMatchesPatched();
          if (reconciled.matched && reconciled.updatedMetadata) {
            reconciledMetadata = reconciled.updatedMetadata;
          } else {
            throw new Error(
              `Word document upload had an ambiguous result and remote content does not match patched bytes. Local backup preserved at ${backup.path}`,
            );
          }
        } else {
          throw error;
        }
      }
    } else {
      const driveDeps: DriveUploadDependencies = {
        graph: deps.graph,
        token: deps.token,
        fetch: deps.fetch,
        sleep: deps.sleep ?? ((ms) => new Promise((r) => setTimeout(r, ms))),
        deadlines: deps.deadlines,
      };
      try {
        const sessionPayload = await deps.graph(config, `${itemPath}/createUploadSession`, {
          method: 'POST',
          headers: { 'If-Match': requiredETag },
          body: JSON.stringify({
            item: {
              '@microsoft.graph.conflictBehavior': 'replace',
            },
          }),
        });
        const uploadUrl = parseSessionUploadUrl(sessionPayload);
        await uploadBytesToSession(uploadUrl, patched.bytes, {
          dependencies: driveDeps,
          findCompletedItem: async () => {
            const check = await verifyRemoteMatchesPatched();
            if (check.matched && check.updatedMetadata) {
              reconciledMetadata = check.updatedMetadata;
              return { id: check.updatedMetadata.id };
            }
            return null;
          },
        });
      } catch (error) {
        if (error instanceof WordETagConflictError) throw error;
        if (
          (error instanceof GraphRequestError && error.status === 412)
          || (error instanceof Error && /HTTP 412\b/u.test(error.message))
        ) {
          throw new WordETagConflictError(
            `Word document was modified remotely before upload (HTTP 412). Local backup preserved at ${backup.path}`,
            backup.path,
          );
        }
        if (isAmbiguousWriteError(error)) {
          const reconciled = await verifyRemoteMatchesPatched();
          if (reconciled.matched && reconciled.updatedMetadata) {
            reconciledMetadata = reconciled.updatedMetadata;
          } else {
            throw new Error(
              `Word document upload session had an ambiguous result and remote content does not match patched bytes. Local backup preserved at ${backup.path}`,
            );
          }
        } else {
          throw error;
        }
      }
    }

    // 5. Post-upload verification
    let updatedMetadata = reconciledMetadata;
    if (!updatedMetadata) {
      const verification = await verifyRemoteMatchesPatched();
      if (!verification.matched || !verification.updatedMetadata) {
        throw new Error(
          `Word document post-upload verification failed: remote bytes do not match patched document. Local backup preserved at ${backup.path}`,
        );
      }
      updatedMetadata = verification.updatedMetadata;
    }

    const webUrl = updatedMetadata.webUrl ?? metadata.webUrl;
    return {
      id: updatedMetadata.id,
      name: updatedMetadata.name,
      size: patched.size,
      ...(webUrl ? { webUrl } : {}),
      ...(input.driveId ? { driveId: input.driveId } : {}),
      previousETag: requiredETag,
      ...(updatedMetadata.eTag ? { eTag: updatedMetadata.eTag } : {}),
      sha256: patched.sha256,
      backup,
      appliedEdits: patched.applied,
      verified: true,
    };
  });
}

async function assertSafeOutputParentDirectory(outputPath: string): Promise<void> {
  const parentDir = dirname(outputPath);
  const info = await lstat(parentDir);
  if (info.isSymbolicLink() || !info.isDirectory()) {
    throw new Error(`Refusing unsafe PDF output directory: ${parentDir}`);
  }
}

export async function exportDriveItemPdf(
  config: AuthConfig,
  input: { itemId: string; driveId?: string; outputPath: string },
  dependencies?: Partial<WordEditDependencies>,
): Promise<PdfExportResult> {
  if (typeof input.outputPath !== 'string' || input.outputPath.length === 0 || input.outputPath.includes('\u0000')) {
    throw new Error('PDF output path must not be empty or contain NUL');
  }
  const absoluteOutputPath = resolve(input.outputPath);
  await assertSafeOutputParentDirectory(absoluteOutputPath);

  const deps = resolveWordDependencies(dependencies);
  const deadlines = resolveTransportDeadlines(WORD_EDIT_TRANSPORT_DEADLINES, deps.deadlines);
  const itemPath = driveItemPathById(input.itemId, input.driveId);

  const bytes = await downloadItemContentBounded(
    config,
    itemPath,
    MAX_PDF_EXPORT_BYTES,
    'PDF export download',
    deps,
    deadlines,
    '?format=pdf',
  );

  if (bytes.length < PDF_SIGNATURE.length || !bytes.subarray(0, PDF_SIGNATURE.length).equals(PDF_SIGNATURE)) {
    throw new Error('Exported PDF response did not start with a valid %PDF- signature');
  }

  await assertSafeOutputParentDirectory(absoluteOutputPath);

  const openFlags = constants.O_WRONLY | constants.O_CREAT | constants.O_EXCL | (constants.O_NOFOLLOW ?? 0);
  let handle: FileHandle;
  try {
    handle = await open(absoluteOutputPath, openFlags, 0o600);
  } catch (error) {
    if (error instanceof Error && 'code' in error && error.code === 'EEXIST') {
      throw new Error(`Refusing to overwrite existing file at ${absoluteOutputPath}`);
    }
    throw error;
  }

  try {
    let written = 0;
    while (written < bytes.length) {
      const result = await handle.write(bytes, written, bytes.length - written);
      if (result.bytesWritten === 0) throw new Error('Could not write exported PDF bytes');
      written += result.bytesWritten;
    }
    await handle.chmod(0o600);
  } catch (error) {
    await handle.close();
    await unlink(absoluteOutputPath).catch(() => undefined);
    throw error;
  }
  await handle.close();

  const sha256 = createHash('sha256').update(bytes).digest('hex');
  return {
    path: absoluteOutputPath,
    bytes: bytes.length,
    sha256,
    itemId: input.itemId,
    ...(input.driveId ? { driveId: input.driveId } : {}),
  };
}
