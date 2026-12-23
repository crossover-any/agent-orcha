import { describe, it, before, after } from 'node:test';
import { strict as assert } from 'node:assert';
import * as fs from 'fs/promises';
import * as path from 'path';
import * as os from 'os';
import { TextLoader, JSONLoader, CSVLoader, PDFLoader, XLSXLoader } from '../../lib/knowledge/loaders/file-loaders.ts';
import JSZip from 'jszip';

/** Build a minimal .xlsx (OOXML zip) with shared strings and an inline sheet. */
async function writeTestXlsx(filePath: string, sheets: Array<{ name: string; rows: string[][] }>) {
  const shared: string[] = [];
  const sharedIndex = (v: string) => {
    const idx = shared.indexOf(v);
    if (idx >= 0) return idx;
    shared.push(v);
    return shared.length - 1;
  };
  const colName = (i: number) => {
    let s = '';
    let n = i + 1;
    while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
    return s;
  };
  const sheetXml = (rows: string[][]) => {
    const body = rows.map((row, r) => {
      const cells = row.map((v, c) => `<c r="${colName(c)}${r + 1}" t="s"><v>${sharedIndex(v)}</v></c>`).join('');
      return `<row r="${r + 1}">${cells}</row>`;
    }).join('');
    return `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${body}</sheetData></worksheet>`;
  };
  const zip = new JSZip();
  const sheetEntries = sheets.map((s, i) => ({ ...s, path: `xl/worksheets/sheet${i + 1}.xml` }));
  zip.file('xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>` +
    sheetEntries.map((s, i) => `<sheet name="${s.name}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') +
    `</sheets></workbook>`);
  zip.file('xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    sheetEntries.map((s, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('') +
    `</Relationships>`);
  for (const s of sheetEntries) zip.file(s.path, sheetXml(s.rows));
  zip.file('xl/sharedStrings.xml',
    `<?xml version="1.0" encoding="UTF-8"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${shared.length}">` +
    shared.map(v => `<si><t>${v}</t></si>`).join('') + `</sst>`);
  await fs.writeFile(filePath, await zip.generateAsync({ type: 'nodebuffer' }));
}

let tmpDir: string;

before(async () => {
  tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'orcha-loader-test-'));
});

after(async () => {
  await fs.rm(tmpDir, { recursive: true, force: true });
});

describe('TextLoader', () => {
  it('should load a text file as a single document', async () => {
    const filePath = path.join(tmpDir, 'test.txt');
    await fs.writeFile(filePath, 'Hello World\nLine two');
    const loader = new TextLoader(filePath);
    const docs = await loader.load();
    assert.equal(docs.length, 1);
    assert.equal(docs[0]!.pageContent, 'Hello World\nLine two');
    assert.equal(docs[0]!.metadata.source, filePath);
  });

  it('should handle empty files', async () => {
    const filePath = path.join(tmpDir, 'empty.txt');
    await fs.writeFile(filePath, '');
    const loader = new TextLoader(filePath);
    const docs = await loader.load();
    assert.equal(docs.length, 1);
    assert.equal(docs[0]!.pageContent, '');
  });
});

describe('JSONLoader', () => {
  it('should load a simple string value', async () => {
    const filePath = path.join(tmpDir, 'string.json');
    await fs.writeFile(filePath, JSON.stringify('hello'));
    const loader = new JSONLoader(filePath);
    const docs = await loader.load();
    assert.equal(docs.length, 1);
    assert.equal(docs[0]!.pageContent, 'hello');
  });

  it('should extract strings from an object', async () => {
    const filePath = path.join(tmpDir, 'obj.json');
    await fs.writeFile(filePath, JSON.stringify({ name: 'Alice', age: 30, city: 'NY' }));
    const loader = new JSONLoader(filePath);
    const docs = await loader.load();
    // Should extract "Alice" and "NY" (strings only, not numbers)
    assert.equal(docs.length, 2);
    assert.equal(docs[0]!.pageContent, 'Alice');
    assert.equal(docs[1]!.pageContent, 'NY');
  });

  it('should extract strings from an array of objects', async () => {
    const filePath = path.join(tmpDir, 'array.json');
    await fs.writeFile(filePath, JSON.stringify([
      { title: 'Post 1', views: 100 },
      { title: 'Post 2', views: 200 },
    ]));
    const loader = new JSONLoader(filePath);
    const docs = await loader.load();
    assert.equal(docs.length, 2);
    assert.equal(docs[0]!.pageContent, 'title: Post 1\nviews: 100');
    assert.equal(docs[1]!.pageContent, 'title: Post 2\nviews: 200');
  });

  it('should handle nested objects', async () => {
    const filePath = path.join(tmpDir, 'nested.json');
    await fs.writeFile(filePath, JSON.stringify({ a: { b: 'deep' } }));
    const loader = new JSONLoader(filePath);
    const docs = await loader.load();
    assert.equal(docs.length, 1);
    assert.equal(docs[0]!.pageContent, 'deep');
  });

  it('should skip non-string values', async () => {
    const filePath = path.join(tmpDir, 'mixed.json');
    await fs.writeFile(filePath, JSON.stringify({ a: 1, b: true, c: null, d: 'text' }));
    const loader = new JSONLoader(filePath);
    const docs = await loader.load();
    assert.equal(docs.length, 1);
    assert.equal(docs[0]!.pageContent, 'text');
  });
});

describe('CSVLoader', () => {
  it('should load CSV with headers', async () => {
    const filePath = path.join(tmpDir, 'data.csv');
    await fs.writeFile(filePath, 'name,age,city\nAlice,30,NY\nBob,25,LA');
    const loader = new CSVLoader(filePath);
    const docs = await loader.load();
    assert.equal(docs.length, 2);
    assert.ok(docs[0]!.pageContent.includes('name: Alice'));
    assert.ok(docs[0]!.pageContent.includes('age: 30'));
    assert.ok(docs[0]!.pageContent.includes('city: NY'));
    assert.equal(docs[0]!.metadata.row, 1);
    assert.equal(docs[1]!.metadata.row, 2);
  });

  it('should return empty for header-only CSV', async () => {
    const filePath = path.join(tmpDir, 'header-only.csv');
    await fs.writeFile(filePath, 'name,age');
    const loader = new CSVLoader(filePath);
    const docs = await loader.load();
    assert.equal(docs.length, 0);
  });

  it('should handle quoted fields with commas', async () => {
    const filePath = path.join(tmpDir, 'quoted.csv');
    await fs.writeFile(filePath, 'name,address\nAlice,"123 Main St, Apt 4"');
    const loader = new CSVLoader(filePath);
    const docs = await loader.load();
    assert.equal(docs.length, 1);
    assert.ok(docs[0]!.pageContent.includes('address: 123 Main St, Apt 4'));
  });

  it('should handle escaped quotes in CSV', async () => {
    const filePath = path.join(tmpDir, 'escaped.csv');
    await fs.writeFile(filePath, 'name,quote\nAlice,"She said ""hello"""');
    const loader = new CSVLoader(filePath);
    const docs = await loader.load();
    assert.equal(docs.length, 1);
    assert.ok(docs[0]!.pageContent.includes('She said "hello"'));
  });

  it('should skip empty lines', async () => {
    const filePath = path.join(tmpDir, 'blanks.csv');
    await fs.writeFile(filePath, 'name\n\nAlice\n\nBob\n');
    const loader = new CSVLoader(filePath);
    const docs = await loader.load();
    assert.equal(docs.length, 2);
  });

  it('should include _rawRow in metadata', async () => {
    const filePath = path.join(tmpDir, 'rawrow.csv');
    await fs.writeFile(filePath, 'a,b\n1,2');
    const loader = new CSVLoader(filePath);
    const docs = await loader.load();
    assert.deepEqual(docs[0]!.metadata._rawRow, { a: '1', b: '2' });
  });
});

describe('PDFLoader', () => {
  it('should throw when pdf-parse is not available', async () => {
    const filePath = path.join(tmpDir, 'test.pdf');
    await fs.writeFile(filePath, 'not a real pdf');
    const loader = new PDFLoader(filePath);
    await assert.rejects(loader.load(), (err: Error) => {
      // It will either fail with "pdf-parse is required" or with a pdf parsing error
      return err instanceof Error;
    });
  });
});

describe('XLSXLoader', () => {
  it('should load each sheet as a document with pipe-separated rows', async () => {
    const filePath = path.join(tmpDir, 'plan.xlsx');
    await writeTestXlsx(filePath, [
      { name: 'Sheet1', rows: [['模块', '负责人'], ['订单', '张三']] },
      { name: '待办', rows: [['任务', '状态'], ['导出 Excel', '待开发']] },
    ]);

    const loader = new XLSXLoader(filePath);
    const docs = await loader.load();
    assert.equal(docs.length, 2);
    assert.equal(docs[0]!.metadata.sheet, 'Sheet1');
    assert.ok(docs[0]!.pageContent.includes('# Sheet: Sheet1'));
    assert.ok(docs[0]!.pageContent.includes('模块 | 负责人'));
    assert.ok(docs[0]!.pageContent.includes('订单 | 张三'));
    assert.equal(docs[1]!.metadata.sheet, '待办');
    assert.ok(docs[1]!.pageContent.includes('导出 Excel | 待开发'));
  });

  it('should throw a clear error for non-xlsx content', async () => {
    const filePath = path.join(tmpDir, 'broken.xlsx');
    await fs.writeFile(filePath, 'not a zip file');
    const loader = new XLSXLoader(filePath);
    await assert.rejects(() => loader.load(), /Failed to read spreadsheet/);
  });
});
