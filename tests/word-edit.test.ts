import { createHash, randomBytes } from 'node:crypto';
import { chmod, lstat, mkdtemp, readFile, rm, stat, symlink, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { buildAuthConfig } from '../src/config.js';
import { GraphRequestError } from '../src/graph.js';
import { createWordDocument } from '../src/word.js';
import {
  applyWordXmlEdits,
  exportDriveItemPdf,
  extractWordOutline,
  patchWordDocumentBytes,
  readRemoteWordDocument,
  safeEditRemoteWordDocument,
  WordETagConflictError,
  type WordEditOperation,
} from '../src/word-edit.js';

const temporaryDirectories: string[] = [];

const testAuthConfig = buildAuthConfig({ clientId: 'test-client', noPersist: true });

async function buildDocxFromBodyXml(
  bodyInnerXml: string,
  extraEntries: Record<string, Buffer | string> = {},
): Promise<Buffer> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>',
  );
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>',
  );
  zip.file(
    'docProps/core.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"></cp:coreProperties>',
  );
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${bodyInnerXml}</w:body></w:document>`,
  );
  for (const [name, content] of Object.entries(extraEntries)) {
    zip.file(name, content);
  }
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

afterEach(async () => {
  vi.restoreAllMocks();
  await Promise.all(temporaryDirectories.splice(0).map((path) => rm(path, { recursive: true, force: true })));
});

describe('extractWordOutline', () => {
  it('extracts paragraphs, styles, list items, entities, tabs, and breaks from a generated DOCX', async () => {
    const generated = await createWordDocument({
      schemaVersion: 1,
      title: 'Quarterly & Annual Report',
      sections: [
        {
          heading: 'Summary',
          paragraphs: ['Revenue grew by 12%.'],
          bullets: ['First item', 'Second item'],
        },
      ],
    });

    const outline = await extractWordOutline(generated.bytes);
    expect(outline.tableCount).toBe(0);
    expect(outline.paragraphCount).toBe(outline.paragraphs.length);
    expect(outline.paragraphs[0]).toMatchObject({
      index: 0,
      location: 'body',
      style: 'Title',
      isListItem: false,
      text: 'Quarterly & Annual Report',
      hasNonTextElements: false,
    });
    expect(outline.paragraphs[1]).toMatchObject({
      index: 1,
      location: 'body',
      style: 'Heading1',
      text: 'Summary',
    });
    expect(outline.paragraphs[2]).toMatchObject({
      index: 2,
      location: 'body',
      isListItem: false,
      text: 'Revenue grew by 12%.',
    });
    expect(outline.paragraphs[3]).toMatchObject({
      index: 3,
      location: 'body',
      isListItem: true,
      text: 'First item',
    });
    expect(outline.paragraphs[4]).toMatchObject({
      index: 4,
      location: 'body',
      isListItem: true,
      text: 'Second item',
    });
  });

  it('tracks table cells accurately including nested tables, comments, PIs, and non-text elements', async () => {
    const bodyXml = [
      '<!-- leading comment -->',
      '<?pi-example test?>',
      '<w:p><w:r><w:t>Intro &amp; </w:t><w:tab/><w:t>Line 1</w:t><w:br/><w:t>Line 2&#x2014;end</w:t></w:r></w:p>',
      '<w:p/>',
      '<w:tbl>',
      '  <w:tr>',
      '    <w:tc><w:p><w:r><w:t>R0C0</w:t></w:r></w:p></w:tc>',
      '    <w:tc>',
      '      <w:p><w:r><w:t>R0C1 before nested</w:t></w:r></w:p>',
      '      <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Nested T1R0C0</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
      '      <w:p><w:r><w:t>R0C1 after nested</w:t></w:r></w:p>',
      '    </w:tc>',
      '  </w:tr>',
      '  <w:tr>',
      '    <w:tc><w:p><w:hyperlink r:id="rId1"><w:r><w:t>Click here</w:t></w:r></w:hyperlink></w:p></w:tc>',
      '    <w:tc><w:p><w:r><w:drawing><wp:inline><a:t>Ignored drawing text</a:t><w:p><w:r><w:t>Ignored textbox</w:t></w:r></w:p></wp:inline></w:drawing><w:t>Caption</w:t></w:r></w:p></w:tc>',
      '  </w:tr>',
      '</w:tbl>',
      '<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Commented</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>',
    ].join('');

    const docx = await buildDocxFromBodyXml(bodyXml);
    const outline = await extractWordOutline(docx);

    expect(outline.tableCount).toBe(2);
    expect(outline.paragraphCount).toBe(9);
    expect(outline.paragraphs[0]).toMatchObject({
      index: 0,
      location: 'body',
      text: 'Intro & \tLine 1\nLine 2\u2014end',
      hasNonTextElements: false,
    });
    expect(outline.paragraphs[1]).toMatchObject({
      index: 1,
      location: 'body',
      text: '',
      hasNonTextElements: false,
    });
    expect(outline.paragraphs[2]).toMatchObject({
      index: 2,
      location: { kind: 'table-cell', table: 0, row: 0, cell: 0 },
      text: 'R0C0',
    });
    expect(outline.paragraphs[3]).toMatchObject({
      index: 3,
      location: { kind: 'table-cell', table: 0, row: 0, cell: 1 },
      text: 'R0C1 before nested',
    });
    expect(outline.paragraphs[4]).toMatchObject({
      index: 4,
      location: { kind: 'table-cell', table: 1, row: 0, cell: 0 },
      text: 'Nested T1R0C0',
    });
    expect(outline.paragraphs[5]).toMatchObject({
      index: 5,
      location: { kind: 'table-cell', table: 0, row: 0, cell: 1 },
      text: 'R0C1 after nested',
    });
    expect(outline.paragraphs[6]).toMatchObject({
      index: 6,
      location: { kind: 'table-cell', table: 0, row: 1, cell: 0 },
      text: 'Click here',
      hasNonTextElements: true,
    });
    expect(outline.paragraphs[7]).toMatchObject({
      index: 7,
      location: { kind: 'table-cell', table: 0, row: 1, cell: 1 },
      text: 'Caption',
      hasNonTextElements: true,
    });
    expect(outline.paragraphs[8]).toMatchObject({
      index: 8,
      location: 'body',
      text: 'Commented',
      hasNonTextElements: true,
    });
  });

  it('detects comment anchors as non-text elements', async () => {
    const docx = await buildDocxFromBodyXml(
      '<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Annotated</w:t></w:r><w:commentRangeEnd w:id="1"/></w:p>',
    );
    const outline = await extractWordOutline(docx);
    expect(outline.paragraphs[0]?.hasNonTextElements).toBe(true);
    expect(outline.paragraphs[0]?.text).toBe('Annotated');
  });
});

describe('applyWordXmlEdits and patchWordDocumentBytes', () => {
  it('replaces a paragraph while preserving w:p attributes, w:pPr, and first w:rPr, and handles tabs/breaks/entities', () => {
    const xml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p w14:paraId="1234"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="1F4E78"/></w:rPr><w:t>Old Title</w:t></w:r><w:r><w:t> extra</w:t></w:r></w:p></w:body></w:document>`;

    const result = applyWordXmlEdits(xml, [
      { op: 'replace_paragraph', paragraphIndex: 0, newText: 'New & <Updated>\tLine 1\nLine 2' },
    ]);

    expect(result.applied).toEqual([
      {
        op: 'replace_paragraph',
        paragraphIndex: 0,
        previousText: 'Old Title extra',
        newText: 'New & <Updated>\tLine 1\nLine 2',
      },
    ]);
    expect(result.xml).toContain('<w:p w14:paraId="1234">');
    expect(result.xml).toContain('<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>');
    expect(result.xml).toContain('<w:rPr><w:b/><w:color w:val="1F4E78"/></w:rPr>');
    expect(result.xml).toContain('<w:t xml:space="preserve">New &amp; &lt;Updated&gt;</w:t><w:tab/><w:t xml:space="preserve">Line 1</w:t><w:br/><w:t xml:space="preserve">Line 2</w:t>');
  });

  it('refuses replace_paragraph on non-text paragraphs unless allowReplacingNonText is true', () => {
    const xml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>See </w:t></w:r><w:hyperlink r:id="rId1"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p></w:body></w:document>`;

    expect(() => applyWordXmlEdits(xml, [
      { op: 'replace_paragraph', paragraphIndex: 0, newText: 'Plain text' },
    ])).toThrow(/non-text elements/u);

    const allowed = applyWordXmlEdits(xml, [
      { op: 'replace_paragraph', paragraphIndex: 0, newText: 'Plain text', allowReplacingNonText: true },
    ]);
    expect(allowed.xml).not.toContain('w:hyperlink');
    expect(allowed.applied[0]?.newText).toBe('Plain text');
  });

  it('replaces text across split runs while preserving untouched runs, formatting, and comment anchors', () => {
    const xml = [
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>',
      '<w:p>',
      '<w:commentRangeStart w:id="5"/>',
      '<w:r><w:rPr><w:b/></w:rPr><w:t>Hello </w:t></w:r>',
      '<w:r><w:rPr><w:i/></w:rPr><w:t>Wor</w:t></w:r>',
      '<w:r><w:rPr><w:u/></w:rPr><w:t>ld!</w:t></w:r>',
      '<w:commentRangeEnd w:id="5"/>',
      '</w:p>',
      '</w:body></w:document>',
    ].join('');

    const result = applyWordXmlEdits(xml, [
      { op: 'replace_text', paragraphIndex: 0, find: 'lo World', replace: 'lo Universe' },
    ]);

    expect(result.applied).toEqual([
      {
        op: 'replace_text',
        paragraphIndex: 0,
        previousText: 'Hello World!',
        newText: 'Hello Universe!',
        occurrencesReplaced: 1,
      },
    ]);
    expect(result.xml).toContain('<w:commentRangeStart w:id="5"/>');
    expect(result.xml).toContain('<w:commentRangeEnd w:id="5"/>');
    expect(result.xml).toContain('<w:rPr><w:b/></w:rPr>');
    expect(result.xml).toContain('<w:rPr><w:i/></w:rPr>');
    expect(result.xml).toContain('<w:rPr><w:u/></w:rPr>');
  });

  it('enforces replace_text match count rules and supports replaceAllInParagraph', () => {
    const xml = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>foo bar foo</w:t></w:r></w:p></w:body></w:document>';

    expect(() => applyWordXmlEdits(xml, [
      { op: 'replace_text', paragraphIndex: 0, find: 'missing', replace: 'x' },
    ])).toThrow(/not found/u);

    expect(() => applyWordXmlEdits(xml, [
      { op: 'replace_text', paragraphIndex: 0, find: 'foo', replace: 'baz' },
    ])).toThrow(/Multiple matches/u);

    const all = applyWordXmlEdits(xml, [
      { op: 'replace_text', paragraphIndex: 0, find: 'foo', replace: 'baz', replaceAllInParagraph: true },
    ]);
    expect(all.applied[0]).toMatchObject({
      previousText: 'foo bar foo',
      newText: 'baz bar baz',
      occurrencesReplaced: 2,
    });
  });

  it('applies multiple edits in any order and sequential edits on the same paragraph without corrupting offsets', () => {
    const xml = [
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>',
      '<w:p><w:r><w:t>Zero</w:t></w:r></w:p>',
      '<w:p><w:r><w:t>One alpha</w:t></w:r></w:p>',
      '<w:p/>',
      '</w:body></w:document>',
    ].join('');

    const edits: WordEditOperation[] = [
      { op: 'replace_paragraph', paragraphIndex: 2, newText: 'Two expanded paragraph' },
      { op: 'replace_text', paragraphIndex: 1, find: 'alpha', replace: 'beta' },
      { op: 'replace_text', paragraphIndex: 1, find: 'beta', replace: 'gamma' },
      { op: 'replace_paragraph', paragraphIndex: 0, newText: 'Zero updated' },
    ];

    const result = applyWordXmlEdits(xml, edits);
    expect(result.applied).toHaveLength(4);
    expect(result.applied[0]?.newText).toBe('Two expanded paragraph');
    expect(result.applied[2]?.newText).toBe('One gamma');
    expect(result.applied[3]?.newText).toBe('Zero updated');
  });

  it('validates edit bounds, paragraph range, and XML-unsafe strings', () => {
    const xml = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hi</w:t></w:r></w:p></w:body></w:document>';

    expect(() => applyWordXmlEdits(xml, [])).toThrow(/1 through 200/u);
    const tooMany: WordEditOperation[] = Array.from({ length: 201 }, () => ({
      op: 'replace_paragraph',
      paragraphIndex: 0,
      newText: 'x',
    }));
    expect(() => applyWordXmlEdits(xml, tooMany)).toThrow(/1 through 200/u);
    expect(() => applyWordXmlEdits(xml, [{ op: 'replace_paragraph', paragraphIndex: 1, newText: 'x' }])).toThrow(/out of range/u);
    expect(() => applyWordXmlEdits(xml, [{ op: 'replace_paragraph', paragraphIndex: 0, newText: 'bad\u0000char' }])).toThrow(/XML/u);
    expect(() => applyWordXmlEdits(xml, [{ op: 'replace_paragraph', paragraphIndex: 0, newText: 'bad\ud800surrogate' }])).toThrow(/XML/u);
    expect(() => applyWordXmlEdits(xml, [{ op: 'replace_text', paragraphIndex: 0, find: '', replace: 'x' }])).toThrow(/empty/u);
  });

  it('patches a DOCX package while preserving unrelated ZIP entries verbatim', async () => {
    const mediaPayload = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
    const originalDocx = await buildDocxFromBodyXml(
      '<w:p><w:r><w:t>Draft v1</w:t></w:r></w:p>',
      { 'word/media/image1.png': mediaPayload },
    );

    const patched = await patchWordDocumentBytes(originalDocx, [
      { op: 'replace_text', paragraphIndex: 0, find: 'v1', replace: 'v2' },
    ]);

    expect(patched.size).toBe(patched.bytes.length);
    expect(patched.sha256).toBe(createHash('sha256').update(patched.bytes).digest('hex'));
    const outline = await extractWordOutline(patched.bytes);
    expect(outline.paragraphs[0]?.text).toBe('Draft v2');

    const reloadedZip = await JSZip.loadAsync(patched.bytes, { checkCRC32: true });
    const preservedMedia = await reloadedZip.file('word/media/image1.png')?.async('nodebuffer');
    expect(preservedMedia).toEqual(mediaPayload);
  });
});

describe('readRemoteWordDocument', () => {
  it('reads metadata, downloads DOCX, and extracts outline', async () => {
    const docx = await buildDocxFromBodyXml('<w:p><w:r><w:t>Hello remote</w:t></w:r></w:p>');
    const result = await readRemoteWordDocument(
      testAuthConfig,
      { itemId: 'item-1', driveId: 'drive-1' },
      {
        graph: async (_cfg, path) => {
          expect(path).toBe('/drives/drive-1/items/item-1?$select=id,name,size,eTag,webUrl,parentReference,file');
          return {
            id: 'item-1',
            name: 'Doc.docx',
            size: docx.length,
            eTag: '"etag-1"',
            webUrl: 'https://contoso.sharepoint.com/Doc.docx',
            file: { mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
          };
        },
        token: async () => 'token-1',
        fetch: async (url) => {
          expect(url).toBe('https://graph.microsoft.com/v1.0/drives/drive-1/items/item-1/content');
          return new Response(new Uint8Array(docx), { status: 200 });
        },
      },
    );

    expect(result.id).toBe('item-1');
    expect(result.eTag).toBe('"etag-1"');
    expect(result.sha256).toBe(createHash('sha256').update(docx).digest('hex'));
    expect(result.outline.paragraphs[0]?.text).toBe('Hello remote');
  });

  it('fails closed when eTag is missing or target is a folder', async () => {
    await expect(readRemoteWordDocument(
      testAuthConfig,
      { itemId: 'item-no-etag' },
      {
        graph: async () => ({ id: 'item-no-etag', name: 'Doc.docx', file: {} }),
        token: async () => 'token',
        fetch: async () => new Response(Buffer.alloc(0), { status: 200 }),
      },
    )).rejects.toThrow(/eTag/u);

    await expect(readRemoteWordDocument(
      testAuthConfig,
      { itemId: 'folder-1' },
      {
        graph: async () => ({ id: 'folder-1', name: 'Folder', eTag: '"e1"', folder: { childCount: 0 } }),
        token: async () => 'token',
        fetch: async () => new Response(Buffer.alloc(0), { status: 200 }),
      },
    )).rejects.toThrow(/folder/u);
  });
});

describe('safeEditRemoteWordDocument', () => {
  it('backs up, patches, uploads with If-Match, and verifies remote SHA-256 on success', async () => {
    const backupDir = await mkdtemp(join(tmpdir(), 'word-safe-edit-'));
    temporaryDirectories.push(backupDir);
    await chmod(backupDir, 0o700);

    const originalDocx = await buildDocxFromBodyXml('<w:p><w:r><w:t>Original text</w:t></w:r></w:p>');
    let currentRemoteBytes = originalDocx;
    let currentETag = '"etag-v1"';
    let putIfMatchHeader: string | null = null;
    let putContentTypeHeader: string | null = null;

    const result = await safeEditRemoteWordDocument(
      testAuthConfig,
      {
        itemId: 'word-1',
        requiredETag: '"etag-v1"',
        edits: [{ op: 'replace_text', paragraphIndex: 0, find: 'Original', replace: 'Updated' }],
        backupDir,
      },
      {
        graph: async () => ({
          id: 'word-1',
          name: 'Notes.docx',
          size: currentRemoteBytes.length,
          eTag: currentETag,
          webUrl: 'https://contoso.sharepoint.com/Notes.docx',
          file: {},
        }),
        token: async () => 'token-edit',
        fetch: async (_url, options) => {
          if (options?.method === 'PUT') {
            const headers = new Headers(options.headers);
            putIfMatchHeader = headers.get('if-match');
            putContentTypeHeader = headers.get('content-type');
            currentRemoteBytes = Buffer.from(options.body as Uint8Array);
            currentETag = '"etag-v2"';
            return new Response(JSON.stringify({ id: 'word-1', eTag: currentETag }), { status: 200 });
          }
          return new Response(new Uint8Array(currentRemoteBytes), { status: 200 });
        },
      },
    );

    expect(putIfMatchHeader).toBe('"etag-v1"');
    expect(putContentTypeHeader).toBe('application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    expect(result.previousETag).toBe('"etag-v1"');
    expect(result.eTag).toBe('"etag-v2"');
    expect(result.verified).toBe(true);
    expect(result.backup.path.endsWith('.backup.docx')).toBe(true);
    expect(await readFile(result.backup.path)).toEqual(originalDocx);
    expect((await extractWordOutline(currentRemoteBytes)).paragraphs[0]?.text).toBe('Updated text');
  });

  it('throws WordETagConflictError before downloading or mutating on pre-flight ETag mismatch', async () => {
    const fetchSpy = vi.fn();
    const backupSpy = vi.fn();

    await expect(safeEditRemoteWordDocument(
      testAuthConfig,
      {
        itemId: 'word-1',
        requiredETag: '"etag-stale"',
        edits: [{ op: 'replace_paragraph', paragraphIndex: 0, newText: 'New' }],
      },
      {
        graph: async () => ({ id: 'word-1', name: 'Notes.docx', eTag: '"etag-newer"', file: {} }),
        token: async () => 'token',
        fetch: fetchSpy,
        backup: backupSpy,
      },
    )).rejects.toBeInstanceOf(WordETagConflictError);

    expect(fetchSpy).not.toHaveBeenCalled();
    expect(backupSpy).not.toHaveBeenCalled();
  });

  it('throws WordETagConflictError with backupPath and skips upload if eTag changes between pre-flight and backup', async () => {
    const backupDir = await mkdtemp(join(tmpdir(), 'word-safe-edit-drift-'));
    temporaryDirectories.push(backupDir);
    await chmod(backupDir, 0o700);
    const originalDocx = await buildDocxFromBodyXml('<w:p><w:r><w:t>Version 2</w:t></w:r></w:p>');

    let metadataCalls = 0;
    const putSpy = vi.fn();
    const sessionSpy = vi.fn();

    let caught: unknown;
    try {
      await safeEditRemoteWordDocument(
        testAuthConfig,
        {
          itemId: 'word-drift',
          requiredETag: '"etag-v1"',
          edits: [{ op: 'replace_paragraph', paragraphIndex: 0, newText: 'Edited' }],
          backupDir,
        },
        {
          graph: async (_cfg, path) => {
            if (path.endsWith('/createUploadSession')) {
              sessionSpy();
              return { uploadUrl: 'https://upload.example.com/unexpected' };
            }
            metadataCalls += 1;
            const eTag = metadataCalls === 1 ? '"etag-v1"' : '"etag-v2"';
            return { id: 'word-drift', name: 'Drift.docx', eTag, file: {} };
          },
          token: async () => 'token',
          fetch: async (_url, options) => {
            if (options?.method === 'PUT') {
              putSpy();
              return new Response('{}', { status: 200 });
            }
            return new Response(new Uint8Array(originalDocx), { status: 200 });
          },
        },
      );
    } catch (error) {
      caught = error;
    }

    expect(caught).toBeInstanceOf(WordETagConflictError);
    const conflict = caught as WordETagConflictError;
    expect(conflict.backupPath).toBeTruthy();
    expect(conflict.message).toContain(conflict.backupPath as string);
    expect(putSpy).not.toHaveBeenCalled();
    expect(sessionSpy).not.toHaveBeenCalled();
    expect(await readFile(conflict.backupPath as string)).toEqual(originalDocx);
  });

  it('throws WordETagConflictError with backupPath on HTTP 412 during upload', async () => {
    const backupDir = await mkdtemp(join(tmpdir(), 'word-safe-edit-412-'));
    temporaryDirectories.push(backupDir);
    await chmod(backupDir, 0o700);
    const originalDocx = await buildDocxFromBodyXml('<w:p><w:r><w:t>Hello</w:t></w:r></w:p>');

    let caught: unknown;
    try {
      await safeEditRemoteWordDocument(
        testAuthConfig,
        {
          itemId: 'word-412',
          requiredETag: '"etag-v1"',
          edits: [{ op: 'replace_paragraph', paragraphIndex: 0, newText: 'Changed' }],
          backupDir,
        },
        {
          graph: async () => ({ id: 'word-412', name: 'Doc.docx', eTag: '"etag-v1"', file: {} }),
          token: async () => 'token',
          fetch: async (_url, options) => {
            if (options?.method === 'PUT') return new Response('Precondition Failed', { status: 412 });
            return new Response(new Uint8Array(originalDocx), { status: 200 });
          },
        },
      );
    } catch (error) {
      caught = error;
    }

    expect(caught).toBeInstanceOf(WordETagConflictError);
    const conflict = caught as WordETagConflictError;
    expect(conflict.backupPath).toBeTruthy();
    expect(conflict.message).toContain(conflict.backupPath as string);
    expect(await readFile(conflict.backupPath as string)).toEqual(originalDocx);
  });

  it('reconciles an ambiguous upload error without retrying PUT when remote already has patched bytes', async () => {
    const backupDir = await mkdtemp(join(tmpdir(), 'word-safe-edit-reconcile-'));
    temporaryDirectories.push(backupDir);
    await chmod(backupDir, 0o700);
    const originalDocx = await buildDocxFromBodyXml('<w:p><w:r><w:t>Before</w:t></w:r></w:p>');
    let currentRemoteBytes = originalDocx;
    let currentETag = '"etag-v1"';
    let putCalls = 0;

    const result = await safeEditRemoteWordDocument(
      testAuthConfig,
      {
        itemId: 'word-rec',
        requiredETag: '"etag-v1"',
        edits: [{ op: 'replace_paragraph', paragraphIndex: 0, newText: 'After' }],
        backupDir,
      },
      {
        graph: async () => ({ id: 'word-rec', name: 'Doc.docx', eTag: currentETag, file: {} }),
        token: async () => 'token',
        fetch: async (_url, options) => {
          if (options?.method === 'PUT') {
            putCalls += 1;
            currentRemoteBytes = Buffer.from(options.body as Uint8Array);
            currentETag = '"etag-v2"';
            return new Response('Service Unavailable', { status: 503 });
          }
          return new Response(new Uint8Array(currentRemoteBytes), { status: 200 });
        },
      },
    );

    expect(putCalls).toBe(1);
    expect(result.verified).toBe(true);
    expect(result.eTag).toBe('"etag-v2"');
  });

  it('fails with backup path on post-upload verification mismatch', async () => {
    const backupDir = await mkdtemp(join(tmpdir(), 'word-safe-edit-mismatch-'));
    temporaryDirectories.push(backupDir);
    await chmod(backupDir, 0o700);
    const originalDocx = await buildDocxFromBodyXml('<w:p><w:r><w:t>Before</w:t></w:r></w:p>');

    await expect(safeEditRemoteWordDocument(
      testAuthConfig,
      {
        itemId: 'word-mis',
        requiredETag: '"etag-v1"',
        edits: [{ op: 'replace_paragraph', paragraphIndex: 0, newText: 'After' }],
        backupDir,
      },
      {
        graph: async () => ({ id: 'word-mis', name: 'Doc.docx', eTag: '"etag-v1"', file: {} }),
        token: async () => 'token',
        fetch: async (_url, options) => {
          if (options?.method === 'PUT') return new Response('{}', { status: 200 });
          // Always return the unpatched original bytes to trigger mismatch
          return new Response(new Uint8Array(originalDocx), { status: 200 });
        },
      },
    )).rejects.toThrow(/backup\.docx/u);
  });

  it('uses createUploadSession with If-Match when patched DOCX exceeds 4 MiB', async () => {
    const backupDir = await mkdtemp(join(tmpdir(), 'word-safe-edit-large-'));
    temporaryDirectories.push(backupDir);
    await chmod(backupDir, 0o700);

    // Add an incompressible 4.2 MiB binary entry so the patched DOCX still exceeds 4 MiB after DEFLATE
    const largeMedia = randomBytes(4_400_000);
    const zip = new JSZip();
    zip.file(
      '[Content_Types].xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>',
    );
    zip.file('_rels/.rels', '<Relationships/>');
    zip.file('docProps/core.xml', '<coreProperties/>');
    zip.file(
      'word/document.xml',
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Large doc</w:t></w:r></w:p></w:body></w:document>',
    );
    zip.file('word/media/large.bin', largeMedia, { compression: 'STORE' });
    const originalLargeDocx = await zip.generateAsync({ type: 'nodebuffer', compression: 'STORE' });
    expect(originalLargeDocx.length).toBeGreaterThan(4 * 1024 * 1024);

    let sessionIfMatch: string | null = null;
    let sessionConflictBehavior: unknown;
    const uploadedChunks: Buffer[] = [];
    let currentRemoteBytes = originalLargeDocx;
    let currentETag = '"etag-large-1"';

    const result = await safeEditRemoteWordDocument(
      testAuthConfig,
      {
        itemId: 'word-large',
        requiredETag: '"etag-large-1"',
        edits: [{ op: 'replace_text', paragraphIndex: 0, find: 'Large doc', replace: 'Large doc v2' }],
        backupDir,
      },
      {
        graph: async (_cfg, path, options) => {
          if (path.endsWith('/createUploadSession')) {
            sessionIfMatch = new Headers(options?.headers).get('if-match');
            const parsed = JSON.parse(String(options?.body)) as { item?: { '@microsoft.graph.conflictBehavior'?: unknown } };
            sessionConflictBehavior = parsed.item?.['@microsoft.graph.conflictBehavior'];
            return { uploadUrl: 'https://upload.example.com/session-1' };
          }
          return { id: 'word-large', name: 'Large.docx', eTag: currentETag, file: {} };
        },
        token: async () => 'token-large',
        sleep: async () => undefined,
        fetch: async (url, options) => {
          if (url === 'https://upload.example.com/session-1' && options?.method === 'PUT') {
            const chunk = Buffer.from(options.body as Uint8Array);
            uploadedChunks.push(chunk);
            const range = new Headers(options.headers).get('content-range') ?? '';
            const match = /^bytes \d+-(\d+)\/(\d+)$/u.exec(range);
            const endInclusive = Number(match?.[1] ?? 0);
            const total = Number(match?.[2] ?? 0);
            if (endInclusive + 1 < total) {
              return new Response(JSON.stringify({ nextExpectedRanges: [`${endInclusive + 1}-`] }), { status: 202 });
            }
            currentRemoteBytes = Buffer.concat(uploadedChunks);
            currentETag = '"etag-large-2"';
            return new Response(JSON.stringify({ id: 'word-large' }), { status: 200 });
          }
          return new Response(new Uint8Array(currentRemoteBytes), { status: 200 });
        },
      },
    );

    expect(sessionIfMatch).toBe('"etag-large-1"');
    expect(sessionConflictBehavior).toBe('replace');
    expect(result.verified).toBe(true);
    expect(result.eTag).toBe('"etag-large-2"');
    expect((await extractWordOutline(currentRemoteBytes)).paragraphs[0]?.text).toBe('Large doc v2');
  }, 20_000);
});

describe('exportDriveItemPdf', () => {
  it('downloads /content?format=pdf, validates %PDF- signature, and writes 0600 file', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'pdf-export-'));
    temporaryDirectories.push(dir);
    const outPath = join(dir, 'report.pdf');
    const pdfBytes = Buffer.from('%PDF-1.7\n1 0 obj\n<<>>\nendobj\n%%EOF\n', 'ascii');

    const result = await exportDriveItemPdf(
      testAuthConfig,
      { itemId: 'doc-1', driveId: 'drive-9', outputPath: outPath },
      {
        token: async () => 'pdf-token',
        fetch: async (url, options) => {
          expect(url).toBe('https://graph.microsoft.com/v1.0/drives/drive-9/items/doc-1/content?format=pdf');
          expect(new Headers(options?.headers).get('authorization')).toBe('Bearer pdf-token');
          return new Response(new Uint8Array(pdfBytes), { status: 200 });
        },
      },
    );

    expect(result).toEqual({
      path: outPath,
      bytes: pdfBytes.length,
      sha256: createHash('sha256').update(pdfBytes).digest('hex'),
      itemId: 'doc-1',
      driveId: 'drive-9',
    });
    expect(await readFile(outPath)).toEqual(pdfBytes);
    expect((await stat(outPath)).mode & 0o777).toBe(0o600);
  });

  it('rejects non-PDF content, existing output files, and symlink parent directories', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'pdf-export-err-'));
    temporaryDirectories.push(dir);

    // Non-PDF signature
    const badPath = join(dir, 'bad.pdf');
    await expect(exportDriveItemPdf(
      testAuthConfig,
      { itemId: 'doc-1', outputPath: badPath },
      {
        token: async () => 'token',
        fetch: async () => new Response('<html>not a pdf</html>', { status: 200 }),
      },
    )).rejects.toThrow(/%PDF-/u);
    await expect(lstat(badPath)).rejects.toMatchObject({ code: 'ENOENT' });

    // Existing file refusal
    const existingPath = join(dir, 'existing.pdf');
    await writeFile(existingPath, 'original', { mode: 0o600 });
    await expect(exportDriveItemPdf(
      testAuthConfig,
      { itemId: 'doc-1', outputPath: existingPath },
      {
        token: async () => 'token',
        fetch: async () => new Response(Buffer.from('%PDF-1.7\n'), { status: 200 }),
      },
    )).rejects.toThrow(/overwrite/u);
    expect(await readFile(existingPath, 'utf8')).toBe('original');

    // Symlink parent directory refusal before network call
    const symlinkSubdir = join(dir, 'link');
    await symlink(dir, symlinkSubdir);
    const fetchSpy = vi.fn();
    await expect(exportDriveItemPdf(
      testAuthConfig,
      { itemId: 'doc-1', outputPath: join(symlinkSubdir, 'out.pdf') },
      {
        token: async () => 'token',
        fetch: fetchSpy,
      },
    )).rejects.toThrow(/unsafe PDF output directory/u);
    expect(fetchSpy).not.toHaveBeenCalled();

    // HTTP error from Graph
    await expect(exportDriveItemPdf(
      testAuthConfig,
      { itemId: 'doc-1', outputPath: join(dir, 'err.pdf') },
      {
        token: async () => 'token',
        fetch: async () => new Response('Not Found', { status: 404 }),
      },
    )).rejects.toBeInstanceOf(GraphRequestError);
  });
});
