import * as fs from 'fs/promises';
import JSZip from 'jszip';
// @ts-ignore - pdf-parse v1 has no type declarations
import pdfParse from 'pdf-parse';
import type { Document } from '../../types/llm-types.ts';

// --- Reusable content parsers (used by both file loaders and WebLoader) ---

function isArrayOfObjects(data: unknown): data is Record<string, unknown>[] {
  return Array.isArray(data)
    && data.length > 0
    && data.every((item) => typeof item === 'object' && item !== null && !Array.isArray(item));
}

function extractStrings(data: unknown): string[] {
  if (typeof data === 'string') return [data];
  if (Array.isArray(data)) return data.flatMap((item) => extractStrings(item));
  if (typeof data === 'object' && data !== null) {
    return Object.values(data).flatMap((val) => extractStrings(val));
  }
  return [];
}

/**
 * Parses JSON content into documents.
 * - Array of objects: each object becomes a document with "key: value" pairs
 *   and _rawRow metadata (supports graph.directMapping)
 * - Other JSON: recursively extracts all string values
 */
export function parseJsonContent(content: string, source: string): Document[] {
  const data = JSON.parse(content);

  if (isArrayOfObjects(data)) {
    return data.map((row, i) => {
      const pairs = Object.entries(row).map(([k, v]) => `${k}: ${v ?? ''}`);
      const rawRow: Record<string, unknown> = { ...row };
      return {
        pageContent: pairs.join('\n'),
        metadata: { source, row: i, _rawRow: rawRow },
      };
    });
  }

  const texts = extractStrings(data);
  return texts.map((text) => ({
    pageContent: text,
    metadata: { source },
  }));
}

function parseCsvLine(line: string): string[] {
  const result: string[] = [];
  let current = '';
  let inQuotes = false;

  for (let i = 0; i < line.length; i++) {
    const char = line[i]!;
    if (char === '"') {
      if (inQuotes && line[i + 1] === '"') {
        current += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (char === ',' && !inQuotes) {
      result.push(current.trim());
      current = '';
    } else {
      current += char;
    }
  }
  result.push(current.trim());
  return result;
}

export function parseCsvContent(content: string, source: string): Document[] {
  const lines = content.split('\n').filter((line) => line.trim().length > 0);
  if (lines.length < 2) return [];

  const headers = parseCsvLine(lines[0]!);
  const documents: Document[] = [];

  for (let i = 1; i < lines.length; i++) {
    const values = parseCsvLine(lines[i]!);
    const pairs = headers.map((h, idx) => `${h}: ${values[idx] ?? ''}`);
    const rawRow: Record<string, string> = {};
    for (let j = 0; j < headers.length; j++) {
      rawRow[headers[j]!] = values[j] ?? '';
    }
    documents.push({
      pageContent: pairs.join('\n'),
      metadata: { source, row: i, _rawRow: rawRow },
    });
  }

  return documents;
}

// --- File loaders ---

/**
 * Simple text file loader. Reads the entire file as a single document.
 */
export class TextLoader {
  private filePath: string;
  constructor(filePath: string) {
    this.filePath = filePath;
  }

  async load(): Promise<Document[]> {
    const content = await fs.readFile(this.filePath, 'utf-8');
    return [({ pageContent: content, metadata: { source: this.filePath } })];
  }
}

/**
 * JSON file loader. Extracts string values from JSON into documents.
 * Handles arrays of objects by extracting all string values from each item.
 */
export class JSONLoader {
  private filePath: string;
  constructor(filePath: string) {
    this.filePath = filePath;
  }

  async load(): Promise<Document[]> {
    const raw = await fs.readFile(this.filePath, 'utf-8');
    return parseJsonContent(raw, this.filePath);
  }
}

/**
 * CSV file loader. Parses CSV and creates one document per row.
 * Each document's content is the row formatted as "column: value" pairs.
 */
export class CSVLoader {
  private filePath: string;
  constructor(filePath: string) {
    this.filePath = filePath;
  }

  async load(): Promise<Document[]> {
    const content = await fs.readFile(this.filePath, 'utf-8');
    return parseCsvContent(content, this.filePath);
  }
}

/**
 * PDF file loader. Uses pdf-parse for extraction.
 */
export class PDFLoader {
  private filePath: string;
  constructor(filePath: string) {
    this.filePath = filePath;
  }

  async load(): Promise<Document[]> {
    const buffer = await fs.readFile(this.filePath);
    const result = await pdfParse(buffer);

    return [{
      pageContent: result?.text || '(No text content found in PDF)',
      metadata: {
        source: this.filePath,
        pdf_pages: result.pages?.length ?? 0,
      },
    }];
  }
}

// --- Spreadsheet (.xlsx) loader ---

function decodeXmlEntities(input: string): string {
  return input
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec: string) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function columnIndexFromRef(ref: string): number {
  const letters = ref.replace(/\d+/g, '').toUpperCase();
  let idx = 0;
  for (const ch of letters) idx = idx * 26 + (ch.charCodeAt(0) - 64);
  return idx - 1;
}

function parseSharedStrings(xml: string | null): string[] {
  if (!xml) return [];
  const result: string[] = [];
  for (const match of xml.matchAll(/<si[^>]*>([\s\S]*?)<\/si>/g)) {
    const body = match[1] ?? '';
    const parts: string[] = [];
    for (const t of body.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)) {
      parts.push(decodeXmlEntities(t[1] ?? ''));
    }
    result.push(parts.join(''));
  }
  return result;
}

function parseSheetRows(xml: string, shared: string[]): string[][] {
  const rows: string[][] = [];
  for (const rowMatch of xml.matchAll(/<row[^>]*>([\s\S]*?)<\/row>/g)) {
    const rowXml = rowMatch[1] ?? '';
    const cells: string[] = [];
    for (const cellMatch of rowXml.matchAll(/<c([^>]*)>([\s\S]*?)<\/c>|<c([^>]*)\/>/g)) {
      const attrs = cellMatch[1] ?? cellMatch[3] ?? '';
      const body = cellMatch[2] ?? '';
      const ref = /r="([A-Z]+\d+)"/i.exec(attrs)?.[1];
      const t = /t="([^"]+)"/.exec(attrs)?.[1];
      let value = '';
      if (t === 'inlineStr') {
        const parts = [...body.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((m) => decodeXmlEntities(m[1] ?? ''));
        value = parts.join('');
      } else {
        const v = /<v[^>]*>([\s\S]*?)<\/v>/.exec(body)?.[1];
        if (v != null) {
          if (t === 's') value = shared[parseInt(v, 10)] ?? '';
          else if (t === 'b') value = v === '1' ? 'true' : 'false';
          else value = decodeXmlEntities(v);
        }
      }
      value = value.replace(/\s+/g, ' ').trim();
      if (!value) continue;
      const col = ref ? columnIndexFromRef(ref) : cells.length;
      while (cells.length < col) cells.push('');
      cells[col] = value;
    }
    if (cells.some((c) => c.trim())) rows.push(cells);
  }
  return rows;
}

async function resolveSheetList(zip: JSZip): Promise<Array<{ name: string; path: string }>> {
  const sheets: Array<{ name: string; path: string }> = [];
  const wbFile = zip.file('xl/workbook.xml');
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (wbFile && relsFile) {
    try {
      const wb = await wbFile.async('text');
      const rels = await relsFile.async('text');
      const relMap = new Map<string, string>();
      for (const relMatch of rels.matchAll(/<Relationship\b[^>]*\/>/g)) {
        const tag = relMatch[0];
        const id = /Id="([^"]+)"/.exec(tag)?.[1];
        const target = /Target="([^"]+)"/.exec(tag)?.[1];
        if (id && target) relMap.set(id, target);
      }
      for (const sheetMatch of wb.matchAll(/<sheet\b[^>]*\/>/g)) {
        const tag = sheetMatch[0];
        const name = decodeXmlEntities(/name="([^"]*)"/.exec(tag)?.[1] ?? '');
        const rid = /r:id="([^"]+)"/.exec(tag)?.[1];
        const target = rid ? relMap.get(rid) : undefined;
        if (!target) continue;
        const normalized = target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^\.\//, '')}`;
        if (zip.file(normalized)) sheets.push({ name: name || normalized, path: normalized });
      }
    } catch { /* fall back to enumerating worksheet files */ }
  }
  if (sheets.length === 0) {
    const worksheetPaths = Object.keys(zip.files)
      .filter((p) => /^xl\/worksheets\/sheet\d+\.xml$/.test(p))
      .sort((a, b) => (parseInt(a.match(/sheet(\d+)/)?.[1] ?? '0', 10) - parseInt(b.match(/sheet(\d+)/)?.[1] ?? '0', 10)));
    for (const p of worksheetPaths) {
      sheets.push({ name: p.split('/').pop() ?? p, path: p });
    }
  }
  return sheets;
}

/**
 * Excel (.xlsx) loader. Parses the workbook with JSZip and flattens each sheet
 * into pipe-separated text rows (one Document per non-empty sheet).
 */
export class XLSXLoader {
  private filePath: string;
  constructor(filePath: string) {
    this.filePath = filePath;
  }

  async load(): Promise<Document[]> {
    const buffer = await fs.readFile(this.filePath);
    let zip: JSZip;
    try {
      zip = await JSZip.loadAsync(buffer);
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      throw new Error(`Failed to read spreadsheet "${this.filePath}": ${msg}. Legacy .xls files are not supported — save as .xlsx.`);
    }

    const sharedXml = await zip.file('xl/sharedStrings.xml')?.async('text') ?? null;
    const shared = parseSharedStrings(sharedXml);
    const sheets = await resolveSheetList(zip);
    const docs: Document[] = [];

    for (const sheet of sheets) {
      const file = zip.file(sheet.path);
      if (!file) continue;
      const xml = await file.async('text');
      const rows = parseSheetRows(xml, shared);
      if (rows.length === 0) continue;
      const lines = [`# Sheet: ${sheet.name}`];
      for (const row of rows) lines.push(row.join(' | '));
      docs.push({
        pageContent: lines.join('\n'),
        metadata: { source: this.filePath, sheet: sheet.name },
      });
    }

    if (docs.length === 0) {
      return [{
        pageContent: '(No text content found in spreadsheet)',
        metadata: { source: this.filePath },
      }];
    }
    return docs;
  }
}
