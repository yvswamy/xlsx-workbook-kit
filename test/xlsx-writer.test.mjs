import test from 'node:test';
import assert from 'node:assert/strict';
import { TextReader, TextWriter, Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter } from '@zip.js/zip.js';
import { assertSafeXlsx, DEFAULT_ARCHIVE_LIMITS, InvalidWorkbookError, ResourceLimitError, ValidationError, Workbook, XlsxReader } from '../dist/index.js';
import { parseSafeXml } from '../dist/io/safe-xml.js';

async function readEntries(buffer) {
  const reader = new ZipReader(new Uint8ArrayReader(new Uint8Array(buffer)));
  try {
    const entries = await reader.getEntries();
    const contents = new Map();
    for (const entry of entries) {
      assert.ok(!contents.has(entry.filename), `Duplicate ZIP entry: ${entry.filename}`);
      contents.set(entry.filename, await entry.getData(new TextWriter()));
    }
    return contents;
  } finally {
    await reader.close();
  }
}

test('workbook properties use optional OOXML parts and survive both read APIs and a rewrite', async () => {
  const workbook = new Workbook();
  workbook.addWorksheet('Data').addRow([42]);
  const plain = await workbook.xlsx.writeBuffer();
  const initial = await readEntries(plain);
  assert.ok(![...initial.keys()].some(path => path.startsWith('docProps/')));
  assert.doesNotMatch(initial.get('_rels/.rels') + initial.get('[Content_Types].xml'), /docProps/);

  const properties = {
    creator: 'Zoë & 李', lastModifiedBy: 'Editor', title: '<Q4> 📊', subject: '',
    description: 'a\r\nb', keywords: 'one, two', category: 'Sales', company: 'A & B',
    created: new Date('2026-12-01T03:04:05.123+05:30'), modified: new Date('2026-12-17T00:00:00Z'),
  };
  workbook.properties = properties;
  const buffer = await workbook.xlsx.writeBuffer();
  const entries = await readEntries(buffer);
  const core = entries.get('docProps/core.xml');
  assert.match(core, /<dc:creator>Zoë &amp; 李<\/dc:creator>/);
  assert.match(core, /<dc:title>&lt;Q4&gt; 📊<\/dc:title>/);
  assert.ok(core.includes('<dcterms:created xsi:type="dcterms:W3CDTF">2026-11-30T21:34:05.123Z</dcterms:created>'));
  assert.match(entries.get('docProps/app.xml'), /<Company>A &amp; B<\/Company>/);
  const rels = parseSafeXml(entries.get('_rels/.rels')).children;
  const types = parseSafeXml(entries.get('[Content_Types].xml')).children;
  assert.equal(new Set(rels.map(node => node.attributes.Id)).size, rels.length);
  for (const [part, rel, mime] of [
    ['core', 'package/2006/relationships/metadata/core-properties', 'package.core-properties'],
    ['app', 'officeDocument/2006/relationships/extended-properties', 'officedocument.extended-properties'],
  ]) {
    const path = `docProps/${part}.xml`;
    assert.deepEqual(rels.filter(n => n.attributes.Target === path).map(n => n.attributes.Type),
      [`http://schemas.openxmlformats.org/${rel}`]);
    assert.deepEqual(types.filter(n => n.attributes.PartName === '/' + path).map(n => n.attributes.ContentType),
      [`application/vnd.openxmlformats-${mime}+xml`]);
  }
  const loaded = await new XlsxReader().readBuffer(buffer);
  assert.deepEqual(loaded.properties, properties);
  const copy = new Workbook();
  await copy.xlsx.load(await loaded.xlsx.writeBuffer());
  assert.deepEqual(copy.properties, properties);
  assert.equal(copy.getWorksheet('Data').getCell(1, 1).value, 42);
  await copy.xlsx.load(plain);
  assert.deepEqual(copy.properties, {});
});

test('company and core properties work independently and invalid input is rejected', async () => {
  const workbook = new Workbook();
  workbook.addWorksheet('Data');
  for (const properties of [{ company: '' }, { title: 'Only' }]) {
    workbook.properties = properties;
    const buffer = await workbook.xlsx.writeBuffer();
    const entries = await readEntries(buffer);
    assert.equal(entries.has('docProps/core.xml'), 'title' in properties);
    assert.equal(entries.has('docProps/app.xml'), 'company' in properties);
    assert.deepEqual((await new XlsxReader().readBuffer(buffer)).properties, properties);
  }
  for (const properties of [null, { modified: new Date(NaN) }, { created: 'today' }, { company: 1 }, { title: '\0' }]) {
    workbook.properties = properties;
    await assert.rejects(workbook.xlsx.writeBuffer(), ValidationError);
  }
});

test('invalid metadata dates fail without replacing the current workbook', async () => {
  const workbook = new Workbook();
  workbook.addWorksheet('Data');
  workbook.properties = { created: new Date('2026-02-01T00:00:00Z') };
  const entries = await readEntries(await workbook.xlsx.writeBuffer());
  const zip = new ZipWriter(new Uint8ArrayWriter());
  for (const [path, xml] of entries) {
    await zip.add(path, new TextReader(xml.replace('2026-02-01', '2026-02-30')));
  }
  await assert.rejects(workbook.xlsx.load((await zip.close()).slice().buffer), InvalidWorkbookError);
  assert.equal(workbook.properties.created.getUTCDate(), 1);
});

test('writeBuffer creates an XLSX ZIP package with workbook and worksheet parts', async () => {
  const workbook = new Workbook();
  const worksheet = workbook.addWorksheet('Data & Results');
  worksheet.addRow(['A & B', 42, true, new Date('2025-01-01T00:00:00.000Z')]);
  worksheet.getCell(2, 1).value = { formula: '1+2', result: 3 };
  worksheet.getCell(2, 2).value = { text: 'Open site', hyperlink: 'https://example.com', tooltip: 'Example' };
  worksheet.getCell(2, 3).value = { richText: [{ text: 'Hello ' }, { text: 'world' }] };
  worksheet.getCell(2, 4).value = { error: '#N/A' };

  const buffer = await workbook.xlsx.writeBuffer();
  assert.ok(buffer instanceof ArrayBuffer);
  assert.equal(new Uint8Array(buffer)[0], 0x50);
  assert.equal(new Uint8Array(buffer)[1], 0x4b);

  const entries = await readEntries(buffer);
  assert.ok(entries.has('[Content_Types].xml'));
  assert.ok(entries.has('xl/styles.xml'));
  assert.match(entries.get('xl/workbook.xml'), /Data &amp; Results/);

  const sheet = entries.get('xl/worksheets/sheet1.xml');
  assert.match(sheet, /A &amp; B/);
  assert.match(sheet, /<v>42<\/v>/);
  assert.match(sheet, /t="b"><v>1<\/v>/);
  assert.match(sheet, /<f>1\+2<\/f><v>3<\/v>/);
  assert.match(sheet, /Hello <\/t><\/r><r><t>world/);
  assert.match(sheet, /t="e"><v>#N\/A<\/v>/);
  assert.match(sheet, /<hyperlink ref="B2" r:id="rId1" tooltip="Example"\/>/);
  assert.match(entries.get('xl/worksheets/_rels/sheet1.xml.rels'), /Target="https:\/\/example.com"/);
});

test('writeBuffer rejects a workbook without worksheets and unsupported formulas', async () => {
  await assert.rejects(() => new Workbook().xlsx.writeBuffer(), ValidationError);

  const workbook = new Workbook();
  workbook.addWorksheet('Data').getCell(1, 1).value = {
    formula: 'SUM(A1:A2)',
    shareType: 'array',
    ref: 'A1:A2',
  };
  await assert.rejects(() => workbook.xlsx.writeBuffer(), /Shared or array formulas/);
});

test('writeBuffer rejects XML-invalid text instead of emitting a broken package', async () => {
  const workbook = new Workbook();
  workbook.addWorksheet('Data').getCell(1, 1).value = 'invalid\u0001text';
  await assert.rejects(() => workbook.xlsx.writeBuffer(), /not allowed in XML/);
});

test('internal, web and email hyperlinks round-trip with separate destinations and tooltips', async () => {
  const workbook = new Workbook();
  const index = workbook.addWorksheet('Index');
  const report = workbook.addWorksheet("Q1 & O'Brien");
  const links = [
    { text: 'Open <report>', hyperlink: "#'Q1 & O''Brien'!$B$2", tooltip: 'Go to "Q1" & review' },
    { text: 'Docs', hyperlink: 'https://example.com/doc?a=1&b=2#part' },
    { text: 'Top', hyperlink: '#A1', tooltip: '' },
    { text: 'Email', hyperlink: 'mailto:team@example.com?subject=A%20B&body=Hello', tooltip: 'Write' },
  ];
  index.addRow(links);
  index.getCell(1, 1).font = { bold: true };
  report.getCell(2, 2).value = { text: 'Back', hyperlink: '#Index!A1' };
  const buffer = await workbook.xlsx.writeBuffer();
  const entries = await readEntries(buffer);
  const xml = entries.get('xl/worksheets/sheet1.xml');
  assert.ok(xml.includes('location="&apos;Q1 &amp; O&apos;&apos;Brien&apos;!$B$2"'));
  assert.ok(xml.includes('tooltip="Go to &quot;Q1&quot; &amp; review"'));
  const nodes = parseSafeXml(xml).children.find(n => n.name === 'hyperlinks').children;
  assert.deepEqual(nodes.map(n => n.attributes['r:id']), [undefined, 'rId1', undefined, 'rId2']);
  assert.equal(nodes[2].attributes.location, 'A1');
  const rels = parseSafeXml(entries.get('xl/worksheets/_rels/sheet1.xml.rels')).children;
  assert.deepEqual(rels.map(n => n.attributes.Target), [links[1].hyperlink, links[3].hyperlink]);
  assert.ok(rels.every(n => n.attributes.TargetMode === 'External' && n.attributes.Type.endsWith('/hyperlink')));
  assert.ok(!entries.has('xl/worksheets/_rels/sheet2.xml.rels'));

  const loaded = await new XlsxReader().readBuffer(buffer);
  const copy = new Workbook();
  await copy.xlsx.load(await loaded.xlsx.writeBuffer());
  for (const book of [loaded, copy]) {
    const sheet = book.getWorksheet('Index');
    assert.deepEqual(links.map((_, i) => sheet.getCell(1, i + 1).value), links);
    assert.equal(sheet.getCell(1, 1).font.bold, true);
    assert.equal(sheet.getCell(1, 1).text, links[0].text);
    assert.deepEqual(book.getWorksheet(2).getCell(2, 2).value, { text: 'Back', hyperlink: '#Index!A1' });
  }
});

test('hyperlink import rejoins Excel URL fragments and respects limits for display-only links', async () => {
  const source = new Workbook();
  source.addWorksheet('Index').addRow([{ text: 'Docs', hyperlink: 'https://example.com/docs' }]);
  const entries = await readEntries(await source.xlsx.writeBuffer());
  const zip = new ZipWriter(new Uint8ArrayWriter());
  for (const [path, xml] of entries) {
    const updated = xml.replace('<hyperlink ref="A1"', '<hyperlink ref="A1" location="part"')
      .replace('</hyperlinks>', '<hyperlink ref="$b$2" location="A1" display="Return"/></hyperlinks>');
    await zip.add(path, new TextReader(updated));
  }
  const buffer = (await zip.close()).slice().buffer;
  const reader = new XlsxReader();
  const sheet = (await reader.readBuffer(buffer)).getWorksheet(1);
  assert.equal(sheet.getCell(1, 1).value.hyperlink, 'https://example.com/docs#part');
  assert.deepEqual(sheet.getCell(2, 2).value, { text: 'Return', hyperlink: '#A1' });
  await assert.rejects(reader.readBuffer(buffer, { ...DEFAULT_ARCHIVE_LIMITS, maxCells: 1 }), ResourceLimitError);
  await assert.rejects(reader.readBuffer(buffer, { ...DEFAULT_ARCHIVE_LIMITS, maxRows: 1 }), ResourceLimitError);
});

test('invalid hyperlink values, locations and relationships fail without replacing a loaded workbook', async () => {
  const source = new Workbook();
  const cell = source.addWorksheet('Index').getCell(1, 1);
  for (const hyperlink of ['', '   ', '#', '#  ', 123, null]) {
    cell.value = { text: 'Invalid', hyperlink };
    await assert.rejects(source.xlsx.writeBuffer(), ValidationError);
  }
  cell.value = { text: 'Top', hyperlink: '#A1' };
  const entries = await readEntries(await source.xlsx.writeBuffer());
  const target = new Workbook();
  const original = target.addWorksheet('Original');
  for (const attr of ['location=""', 'r:id="missing"', 'r:id="missing" location="A1"']) {
    const zip = new ZipWriter(new Uint8ArrayWriter());
    for (const [path, xml] of entries) {
      await zip.add(path, new TextReader(xml.replace('location="A1"', attr)));
    }
    await assert.rejects(target.xlsx.load((await zip.close()).slice().buffer), InvalidWorkbookError);
    assert.equal(target.getWorksheet(1), original);
  }
});

test('cell indentation round-trips with inherited row formatting and explicit zero', async () => {
  const source = new Workbook();
  const sheet = source.addWorksheet('Outline');
  sheet.addRow(['Parent', 'Child', 'Amount', 'Limit', 'Plain']);
  sheet.getRow(1).font = { bold: true };
  sheet.getCell(1, 1).alignment = { indent: 0 };
  sheet.getCell(1, 2).alignment = { horizontal: 'left', indent: 2, wrapText: true };
  sheet.setCellStyle('C1', { alignment: { horizontal: 'right', indent: 3 } });
  sheet.getCell(1, 4).alignment = { indent: 250 };

  const buffer = await source.xlsx.writeBuffer();
  const entries = await readEntries(buffer);
  const styles = parseSafeXml(entries.get('xl/styles.xml'));
  const formats = styles.children.find(node => node.name === 'cellXfs').children;
  const cells = parseSafeXml(entries.get('xl/worksheets/sheet1.xml')).children
    .find(node => node.name === 'sheetData').children[0].children;
  const format = formats[Number(cells[1].attributes.s)];
  assert.equal(format.attributes.applyAlignment, '1');
  assert.equal(format.attributes.applyFont, '1');
  assert.equal(format.children.find(node => node.name === 'alignment').attributes.indent, '2');

  const loaded = await new XlsxReader().readBuffer(buffer);
  const copy = new Workbook();
  await copy.xlsx.load(await loaded.xlsx.writeBuffer());
  for (const workbook of [loaded, copy]) {
    const data = workbook.getWorksheet('Outline');
    assert.deepEqual([1, 2, 3, 4, 5].map(i => data.getCell(1, i).alignment?.indent), [0, 2, 3, 250, undefined]);
    assert.equal(data.getCell(1, 2).font.bold, true);
    assert.equal(data.getCell(1, 2).alignment.wrapText, true);
    assert.equal(data.getCell(1, 3).alignment.horizontal, 'right');
    assert.equal(data.getCell(1, 2).value, 'Child');
  }
});

test('writing rejects invalid indentation on cells, rows and columns', async () => {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Data');
  sheet.addRow(['Item']);
  for (const target of [sheet.getCell(1, 1), sheet.getRow(1), sheet.getColumn(1)]) {
    for (const indent of [-1, 251, 1.5, NaN, Infinity, '2', null, false]) {
      target.alignment = { indent };
      await assert.rejects(workbook.xlsx.writeBuffer(), ValidationError);
    }
    target.alignment = undefined;
  }
});

test('malformed indent XML fails without replacing the current workbook', async () => {
  const source = new Workbook();
  const sheet = source.addWorksheet('Source');
  sheet.addRow(['Item']);
  sheet.getCell(1, 1).alignment = { indent: 2 };
  const entries = await readEntries(await source.xlsx.writeBuffer());
  const target = new Workbook();
  const original = target.addWorksheet('Original');
  for (const value of ['', '1e2', '0x10', '2.5', '-1', '251']) {
    const zip = new ZipWriter(new Uint8ArrayWriter());
    for (const [path, xml] of entries) {
      await zip.add(path, new TextReader(xml.replace('indent="2"', `indent="${value}"`)));
    }
    await assert.rejects(target.xlsx.load((await zip.close()).slice().buffer), InvalidWorkbookError);
    assert.equal(target.getWorksheet(1), original);
  }
});

test('default column width follows worksheet changes while explicit overrides survive both readers', async () => {
  const source = new Workbook();
  const sheet = source.addWorksheet('Data', { defaultColumnWidth: 18.5, defaultRowHeight: 22.5 });
  sheet.columns = [
    { header: 'Inherited', key: 'label' },
    { width: 9 },
    { width: 18.5 },
    { hidden: true },
    { style: { font: { bold: true } } },
  ];
  sheet.getColumn(6).width = 28;
  assert.equal(sheet.getColumn('label').width, 18.5);
  source.addWorksheet('Maximum', { defaultColumnWidth: 255.7109375 });
  const buffer = await source.xlsx.writeBuffer();
  const entries = await readEntries(buffer);
  const xml = entries.get('xl/worksheets/sheet1.xml');
  assert.ok(xml.includes('<sheetFormatPr defaultColWidth="18.5" defaultRowHeight="22.5" customHeight="1"/>'));
  assert.ok(xml.includes('<col min="1" max="1" width="18.5"/>'));
  assert.ok(xml.includes('<col min="2" max="2" width="9" customWidth="1"/>'));
  assert.ok(xml.includes('<col min="3" max="3" width="18.5" customWidth="1"/>'));
  assert.ok(xml.includes('<col min="4" max="4" width="18.5" hidden="1"/>'));
  assert.doesNotMatch(entries.get('xl/worksheets/sheet2.xml'), /<cols>/);

  const loaded = await new XlsxReader().readBuffer(buffer);
  const copy = new Workbook();
  await copy.xlsx.load(await loaded.xlsx.writeBuffer());
  for (const workbook of [source, loaded, copy]) {
    const data = workbook.getWorksheet('Data');
    assert.equal(data.defaultColumnWidth, 18.5);
    assert.equal(data.defaultRowHeight, 22.5);
    assert.equal(workbook.getWorksheet('Maximum').defaultColumnWidth, 255.7109375);
    assert.equal(data.getColumn(4).hidden, true);
    assert.equal(data.getColumn(5).font.bold, true);
    data.defaultColumnWidth = 14;
    assert.deepEqual([1, 2, 3, 4, 5, 6, 99].map(i => data.getColumn(i).width), [14, 9, 18.5, 14, 14, 28, 14]);
  }
});

test('clearing default column width restores legacy output and leaves explicit widths intact', async () => {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Default');
  assert.equal(sheet.defaultColumnWidth, undefined);
  const column = sheet.getColumn(1);
  assert.equal(column.width, 9);
  sheet.getColumn(2).width = 21;
  sheet.defaultColumnWidth = 12;
  assert.equal(column.width, 12);
  sheet.defaultColumnWidth = undefined;
  assert.equal(column.width, 9);
  const entries = await readEntries(await workbook.xlsx.writeBuffer());
  const xml = entries.get('xl/worksheets/sheet1.xml');
  assert.doesNotMatch(xml, /defaultColWidth/);
  assert.ok(xml.includes('<col min="1" max="1" width="9" customWidth="1"/>'));
  assert.ok(xml.includes('<col min="2" max="2" width="21" customWidth="1"/>'));
});

test('invalid default column widths fail without changing the worksheet or replacing the workbook', async () => {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Report', { defaultColumnWidth: 16 });
  for (const defaultColumnWidth of [0, -1, 256, Infinity, NaN, '18', null, true]) {
    assert.throws(() => workbook.addWorksheet('Bad', { defaultColumnWidth }), ValidationError);
    assert.throws(() => { sheet.defaultColumnWidth = defaultColumnWidth; }, ValidationError);
  }
  assert.equal(workbook.worksheets.length, 1);
  assert.equal(sheet.defaultColumnWidth, 16);
  const entries = await readEntries(await workbook.xlsx.writeBuffer());
  for (const value of ['', '0x10', '256', '-1']) {
    const zip = new ZipWriter(new Uint8ArrayWriter());
    for (const [path, xml] of entries) {
      await zip.add(path, new TextReader(xml.replace('defaultColWidth="16"', `defaultColWidth="${value}"`)));
    }
    await assert.rejects(workbook.xlsx.load((await zip.close()).slice().buffer), InvalidWorkbookError);
    assert.equal(workbook.getWorksheet(1), sheet);
  }
});

test('default row height uses worksheet-level Excel flags and round-trips through both readers', async () => {
  const source = new Workbook();
  assert.equal(source.addWorksheet('Default').defaultRowHeight, 15);
  const custom = source.addWorksheet('Custom', { defaultRowHeight: 22.5 });
  custom.addRow(['Report']);
  source.addWorksheet('Maximum').defaultRowHeight = 409.5;
  source.addWorksheet('Zero', { defaultRowHeight: 0 });
  source.addWorksheet('Reset', { defaultRowHeight: 30 }).defaultRowHeight = 15;
  const buffer = await source.xlsx.writeBuffer();
  const entries = await readEntries(buffer);
  const xml = index => entries.get(`xl/worksheets/sheet${index}.xml`);
  for (const index of [1, 5]) assert.ok(xml(index).includes('<sheetFormatPr defaultRowHeight="15"/>'));
  assert.ok(xml(2).includes('<sheetFormatPr defaultRowHeight="22.5" customHeight="1"/>'));
  assert.doesNotMatch(xml(2), /<row\b[^>]*\bht=/);
  assert.ok(xml(3).includes('<sheetFormatPr defaultRowHeight="409.5" customHeight="1"/>'));
  assert.ok(xml(4).includes('<sheetFormatPr defaultRowHeight="0" customHeight="1" zeroHeight="1"/>'));

  const loaded = await new XlsxReader().readBuffer(buffer);
  const copy = new Workbook();
  await copy.xlsx.load(await loaded.xlsx.writeBuffer());
  for (const workbook of [loaded, copy]) {
    assert.deepEqual(workbook.worksheets.map(sheet => sheet.defaultRowHeight), [15, 22.5, 409.5, 0, 15]);
    assert.equal(workbook.getWorksheet('Custom').getCell(1, 1).value, 'Report');
    assert.equal(workbook.getWorksheet('Maximum').rowCount, 0);
  }
});

test('invalid default row heights cannot be assigned or used to add a worksheet', () => {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Data', { defaultRowHeight: 18 });
  for (const defaultRowHeight of [-1, 410, Infinity, NaN, '18', null, true]) {
    assert.throws(() => workbook.addWorksheet('Bad', { defaultRowHeight }), ValidationError);
    assert.throws(() => { sheet.defaultRowHeight = defaultRowHeight; }, ValidationError);
  }
  assert.equal(workbook.worksheets.length, 1);
  assert.equal(sheet.defaultRowHeight, 18);
});

test('default row height import supports legacy files and rejects malformed values atomically', async () => {
  const source = new Workbook();
  source.addWorksheet('Incoming');
  const entries = await readEntries(await source.xlsx.writeBuffer());
  const target = new Workbook();
  for (const value of [null, '24', '', '0x10', 'NaN', '-1', '410']) {
    const zip = new ZipWriter(new Uint8ArrayWriter());
    const format = value === null ? '' : `<sheetFormatPr defaultRowHeight="${value}"/>`;
    for (const [path, xml] of entries) {
      await zip.add(path, new TextReader(xml.replace('<sheetFormatPr defaultRowHeight="15"/>', format)));
    }
    const buffer = (await zip.close()).slice().buffer;
    if (value === null || value === '24') {
      await target.xlsx.load(buffer);
      assert.equal(target.getWorksheet(1).defaultRowHeight, value === null ? 15 : 24);
    } else {
      const original = target.getWorksheet(1);
      await assert.rejects(target.xlsx.load(buffer), InvalidWorkbookError);
      assert.equal(target.getWorksheet(1), original);
    }
  }
});

test('worksheet zoom round-trips independently with gridlines and frozen panes', async () => {
  const source = new Workbook();
  assert.equal(source.addWorksheet('Default').zoomScale, 100);
  source.addWorksheet('Small', { zoomScale: 10 });
  source.addWorksheet('Large').zoomScale = 400;
  const combined = source.addWorksheet('Combined', { zoomScale: 125, showGridLines: false });
  combined.freezePanes = { rows: 1, columns: 2 };
  source.addWorksheet('Reset', { zoomScale: 85 }).zoomScale = 100;

  const buffer = await source.xlsx.writeBuffer();
  const entries = await readEntries(buffer);
  const xml = index => entries.get(`xl/worksheets/sheet${index}.xml`);
  assert.doesNotMatch(xml(1), /zoomScale/);
  assert.ok(xml(2).includes('<sheetView workbookViewId="0" zoomScale="10"/>'));
  assert.ok(xml(3).includes('zoomScale="400"'));
  assert.ok(xml(4).includes('showGridLines="0" zoomScale="125"><pane'));
  assert.doesNotMatch(xml(5), /zoomScale/);

  const loaded = await new XlsxReader().readBuffer(buffer);
  const copy = new Workbook();
  await copy.xlsx.load(await loaded.xlsx.writeBuffer());
  for (const workbook of [loaded, copy]) {
    assert.deepEqual(workbook.worksheets.map(sheet => sheet.zoomScale), [100, 10, 400, 125, 100]);
    assert.equal(workbook.getWorksheet('Combined').showGridLines, false);
    assert.deepEqual(workbook.getWorksheet('Combined').freezePanes, { rows: 1, columns: 2 });
  }
});

test('invalid worksheet zoom values do not modify the workbook', () => {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Report', { zoomScale: 90 });
  for (const zoomScale of [9, 401, 75.5, NaN, Infinity, '100', null, false]) {
    assert.throws(() => workbook.addWorksheet('Bad', { zoomScale }), ValidationError);
    assert.throws(() => { sheet.zoomScale = zoomScale; }, ValidationError);
  }
  assert.equal(sheet.zoomScale, 90);
  assert.equal(workbook.worksheets.length, 1);
});

test('invalid worksheet zoom XML fails without replacing the current workbook', async () => {
  const source = new Workbook();
  source.addWorksheet('Incoming', { zoomScale: 120 });
  const entries = await readEntries(await source.xlsx.writeBuffer());
  const target = new Workbook();
  const original = target.addWorksheet('Original');
  for (const value of ['9', '401', '85.5', '1e2', '']) {
    const zip = new ZipWriter(new Uint8ArrayWriter());
    for (const [path, xml] of entries) {
      await zip.add(path, new TextReader(xml.replace('zoomScale="120"', `zoomScale="${value}"`)));
    }
    await assert.rejects(target.xlsx.load((await zip.close()).slice().buffer), InvalidWorkbookError);
    assert.equal(target.getWorksheet(1), original);
  }
});

test('gridline visibility round-trips per worksheet with and without frozen panes', async () => {
  const source = new Workbook();
  const plain = source.addWorksheet('Default');
  assert.equal(plain.showGridLines, true);
  source.addWorksheet('Off', { showGridLines: false });
  const frozen = source.addWorksheet('Frozen');
  frozen.showGridLines = false;
  frozen.freezePanes = { rows: 1, columns: 2 };
  const restored = source.addWorksheet('Restored', { showGridLines: false });
  restored.showGridLines = true;
  restored.freezePanes = { rows: 1 };

  const buffer = await source.xlsx.writeBuffer();
  const entries = await readEntries(buffer);
  const xml = index => entries.get(`xl/worksheets/sheet${index}.xml`);
  assert.ok(xml(1).includes('<sheetViews><sheetView workbookViewId="0"/></sheetViews>'));
  assert.ok(xml(2).includes('<sheetView workbookViewId="0" showGridLines="0"/>'));
  assert.ok(xml(3).includes('<sheetView workbookViewId="0" showGridLines="0"><pane'));
  assert.doesNotMatch(xml(4), /showGridLines/);

  const loaded = await new XlsxReader().readBuffer(buffer);
  const copy = new Workbook();
  await copy.xlsx.load(await loaded.xlsx.writeBuffer());
  for (const workbook of [loaded, copy]) {
    assert.deepEqual(workbook.worksheets.map(sheet => sheet.showGridLines), [true, false, false, true]);
    assert.deepEqual(workbook.getWorksheet('Frozen').freezePanes, { rows: 1, columns: 2 });
    assert.deepEqual(workbook.getWorksheet('Restored').freezePanes, { rows: 1 });
  }
});

test('gridline visibility rejects non-booleans without changing the worksheet', () => {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Data');
  for (const showGridLines of [null, 'false', 0, 1]) {
    assert.throws(() => workbook.addWorksheet('Invalid', { showGridLines }), ValidationError);
    assert.throws(() => { sheet.showGridLines = showGridLines; }, ValidationError);
  }
  assert.equal(sheet.showGridLines, true);
  assert.equal(workbook.worksheets.length, 1);
});

test('gridline XML supports boolean encodings and rejects invalid values on load', async () => {
  const source = new Workbook();
  source.addWorksheet('Grid');
  const entries = await readEntries(await source.xlsx.writeBuffer());
  const workbook = new Workbook();
  for (const value of ['1', 'true', '0', 'false', 'invalid']) {
    const zip = new ZipWriter(new Uint8ArrayWriter());
    for (const [path, xml] of entries) {
      await zip.add(path, new TextReader(xml.replace('<sheetView ', `<sheetView showGridLines="${value}" `)));
    }
    const buffer = (await zip.close()).slice().buffer;
    if (value === 'invalid') {
      await assert.rejects(workbook.xlsx.load(buffer), InvalidWorkbookError);
      assert.equal(workbook.getWorksheet('Grid').showGridLines, false);
    } else {
      await workbook.xlsx.load(buffer);
      assert.equal(workbook.getWorksheet('Grid').showGridLines, value === '1' || value === 'true');
    }
  }
});

test('sheet tab colors round-trip through both readers without affecting other sheets or views', async () => {
  const source = new Workbook();
  const color = { argb: 'FF4472C4' };
  const direct = source.addWorksheet('Direct', { tabColor: color });
  color.argb = 'FFFF0000';
  direct.freezePanes = { rows: 1 };
  source.addWorksheet('Theme', { state: 'hidden' }).tabColor = { theme: 0, tint: -0.25 };
  source.addWorksheet('Palette', { tabColor: { indexed: 10 } });
  source.addWorksheet('Automatic', { tabColor: { auto: true } });
  const plain = source.addWorksheet('Plain');
  assert.equal(plain.tabColor, null);
  plain.tabColor = { theme: 11, tint: 1 };
  plain.tabColor = null;

  const buffer = await source.xlsx.writeBuffer();
  const entries = await readEntries(buffer);
  const xml = index => entries.get(`xl/worksheets/sheet${index}.xml`);
  assert.ok(xml(1).includes('<sheetPr><tabColor rgb="FF4472C4"/></sheetPr><sheetViews>'));
  assert.ok(xml(2).includes('<tabColor theme="0" tint="-0.25"/>'));
  assert.ok(xml(3).includes('<tabColor indexed="10"/>'));
  assert.ok(xml(4).includes('<tabColor auto="1"/>'));
  assert.doesNotMatch(xml(5), /<sheetPr\b|<tabColor/);

  const loaded = await new XlsxReader().readBuffer(buffer);
  const copy = new Workbook();
  await copy.xlsx.load(await loaded.xlsx.writeBuffer());
  for (const workbook of [loaded, copy]) {
    assert.deepEqual(workbook.worksheets.map(sheet => sheet.tabColor), [
      { argb: 'FF4472C4' }, { theme: 0, tint: -0.25 }, { indexed: 10 }, { auto: true }, null,
    ]);
    assert.equal(workbook.getWorksheet('Direct').freezePanes.rows, 1);
    assert.equal(workbook.getWorksheet('Theme').state, 'hidden');
  }
});

test('invalid tab colors leave existing worksheets unchanged', () => {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Report', { tabColor: { indexed: 0 } });
  for (const tabColor of ['red', {}, { argb: '4472C4' }, { argb: 'FFZZ0011' }, { theme: -1 },
    { indexed: 66 }, { theme: 1.5 }, { theme: 12 }, { indexed: 2, theme: 1 }, { auto: false },
    { theme: 1, tint: NaN }, { indexed: 1, tint: 1.01 }]) {
    assert.throws(() => workbook.addWorksheet('Bad', { tabColor }), ValidationError);
    assert.throws(() => { sheet.tabColor = tabColor; }, ValidationError);
  }
  assert.equal(workbook.worksheets.length, 1);
  assert.deepEqual(sheet.tabColor, { indexed: 0 });
});

test('invalid tab color XML fails without replacing the loaded workbook', async () => {
  const workbook = new Workbook();
  workbook.addWorksheet('Report', { tabColor: { theme: 4 } });
  const entries = await readEntries(await workbook.xlsx.writeBuffer());
  const zip = new ZipWriter(new Uint8ArrayWriter());
  for (const [path, xml] of entries) {
    await zip.add(path, new TextReader(xml.replace('<tabColor theme="4"', '<tabColor theme="4" tint="-2"')));
  }
  await assert.rejects(workbook.xlsx.load((await zip.close()).slice().buffer), InvalidWorkbookError);
  assert.deepEqual(workbook.getWorksheet('Report').tabColor, { theme: 4 });
});

test('active worksheet accepts name, ID or object and falls back to the first visible sheet', async () => {
  const workbook = new Workbook();
  assert.equal(workbook.activeWorksheet, undefined);
  const hidden = workbook.addWorksheet('Hidden', { state: 'hidden' });
  const lists = workbook.addWorksheet('Lists', { state: 'veryHidden' });
  assert.equal(workbook.activeWorksheet, undefined);
  const first = workbook.addWorksheet('First');
  const last = workbook.addWorksheet('Last');
  assert.equal(workbook.activeWorksheet, first);
  workbook.activeWorksheet = 'last';
  assert.equal(workbook.activeWorksheet, last);
  workbook.activeWorksheet = first.id;
  assert.equal(workbook.activeWorksheet, first);
  workbook.activeWorksheet = last;
  last.name = 'Renamed';
  assert.equal(workbook.activeWorksheet, last);
  const other = new Workbook().addWorksheet('First');
  for (const value of [other, hidden, lists, 'Missing', 0, 99, null]) {
    assert.throws(() => { workbook.activeWorksheet = value; }, ValidationError);
    assert.equal(workbook.activeWorksheet, last);
  }
  last.state = 'hidden';
  assert.equal(workbook.activeWorksheet, first);
  const entries = await readEntries(await workbook.xlsx.writeBuffer());
  assert.match(entries.get('xl/workbook.xml'), /activeTab="2"/);
  last.state = 'visible';
  assert.equal(workbook.activeWorksheet, last);
  workbook.activeWorksheet = undefined;
  assert.equal(workbook.activeWorksheet, first);
});

test('active worksheet round-trips by tab position and resets on a subsequent default load', async () => {
  const source = new Workbook();
  source.addWorksheet('Cover');
  source.addWorksheet('Lists', { state: 'veryHidden' });
  const report = source.addWorksheet('Report', { zoomScale: 125, showGridLines: false });
  report.freezePanes = { rows: 1 };
  const plain = await source.xlsx.writeBuffer();
  source.activeWorksheet = report.id;
  const buffer = await source.xlsx.writeBuffer();
  const entries = await readEntries(buffer);
  assert.match(entries.get('xl/workbook.xml'), /<workbookView activeTab="2"\/>/);
  const loaded = await new XlsxReader().readBuffer(buffer);
  assert.equal(loaded.activeWorksheet, loaded.getWorksheet('Report'));
  const copy = new Workbook();
  await copy.xlsx.load(await loaded.xlsx.writeBuffer());
  assert.equal(copy.activeWorksheet, copy.getWorksheet('Report'));
  assert.equal(copy.activeWorksheet.workbook, copy);
  assert.equal(copy.activeWorksheet.zoomScale, 125);
  assert.equal(copy.activeWorksheet.showGridLines, false);
  assert.deepEqual(copy.activeWorksheet.freezePanes, { rows: 1 });
  await copy.xlsx.load(plain);
  assert.equal(copy.activeWorksheet, copy.getWorksheet('Cover'));
});

test('activeTab import skips hidden targets and rejects invalid indices without replacing the workbook', async () => {
  const source = new Workbook();
  source.addWorksheet('Cover');
  source.addWorksheet('Hidden', { state: 'hidden' });
  const entries = await readEntries(await source.xlsx.writeBuffer());
  const target = new Workbook();
  for (const value of ['1', '-1', '2', '0.5', '1e0', '']) {
    const zip = new ZipWriter(new Uint8ArrayWriter());
    for (const [path, xml] of entries) {
      await zip.add(path, new TextReader(xml.replace('<workbookView/>', `<workbookView activeTab="${value}"/>`)));
    }
    const buffer = (await zip.close()).slice().buffer;
    if (value === '1') {
      await target.xlsx.load(buffer);
      assert.equal(target.activeWorksheet.name, 'Cover');
      assert.equal(target.getWorksheet('Hidden').state, 'hidden');
    } else {
      const previous = target.activeWorksheet;
      await assert.rejects(target.xlsx.load(buffer), InvalidWorkbookError);
      assert.equal(target.activeWorksheet, previous);
    }
  }
});

test('sheet visibility survives both read APIs and keeps the first visible tab active', async () => {
  const workbook = new Workbook();
  const first = workbook.addWorksheet('First');
  assert.equal(first.state, 'visible');
  first.state = 'hidden';
  workbook.addWorksheet('Lists', { state: 'veryHidden' });
  workbook.addWorksheet('Report', { state: 'visible' });
  const buffer = await workbook.xlsx.writeBuffer();
  const xml = (await readEntries(buffer)).get('xl/workbook.xml');
  assert.match(xml, /<workbookView activeTab="2"\/>/);
  const loaded = await new XlsxReader().readBuffer(buffer);
  const states = ['hidden', 'veryHidden', 'visible'];
  assert.deepEqual(loaded.worksheets.map(sheet => sheet.state), states);
  const copy = new Workbook();
  await copy.xlsx.load(await loaded.xlsx.writeBuffer());
  assert.deepEqual(copy.worksheets.map(sheet => sheet.state), states);
  copy.getWorksheet('First').state = 'visible';
  const updated = (await readEntries(await copy.xlsx.writeBuffer())).get('xl/workbook.xml');
  assert.doesNotMatch(updated, /activeTab=|state="hidden"/);
});

test('invalid worksheet states cannot be assigned or added', () => {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Report');
  for (const state of ['veryhidden', 'hidden" bad="value', null, 1]) {
    assert.throws(() => workbook.addWorksheet('Invalid', { state }), ValidationError);
    assert.throws(() => { sheet.state = state; }, ValidationError);
  }
  assert.equal(sheet.state, 'visible');
  assert.equal(workbook.worksheets.length, 1);
});

test('writeBuffer serializes styles and modeled worksheet features', async () => {
  const workbook = new Workbook();
  const worksheet = workbook.addWorksheet('Hidden', { state: 'veryHidden' });
  worksheet.columns = [{ header: 'Choice', key: 'choice', width: 24, hidden: true }];
  worksheet.getCell(1, 1).font = { bold: true, color: { argb: 'FFFF0000' } };
  worksheet.getCell(1, 1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD3D3D3' } };
  worksheet.getCell(1, 1).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  worksheet.getCell(2, 1).numFmt = '0.00';
  worksheet.getCell(2, 1).protection = { locked: false };
  worksheet.getCell(2, 1).dataValidation = {
    type: 'list',
    allowBlank: true,
    formulae: ['"One,Two"'],
    showErrorMessage: true,
    errorTitle: 'Invalid choice',
    error: 'Choose an item from the list',
  };
  worksheet.getCell(2, 1).value = 1.25;
  worksheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: 10, column: 1 } };
  worksheet.protection = { selectLockedCells: false, formatCells: true, autoFilter: true };

  const entries = await readEntries(await workbook.xlsx.writeBuffer());
  const styles = entries.get('xl/styles.xml');
  const sheet = entries.get('xl/worksheets/sheet1.xml');
  assert.match(entries.get('xl/workbook.xml'), /state="veryHidden"/);
  assert.match(styles, /<b\/>/);
  assert.match(styles, /rgb="FFFF0000"/);
  assert.match(styles, /patternType="solid"/);
  assert.match(styles, /numFmtId="2"/);
  assert.match(styles, /locked="0"/);
  assert.match(sheet, /width="24" customWidth="1" hidden="1"/);
  assert.match(sheet, /<sheetProtection sheet="1" selectLockedCells="1" formatCells="0" autoFilter="0"\/>/);
  assert.match(sheet, /<autoFilter ref="A1:A10"\/>/);
  assert.match(sheet, /<dataValidation type="list" allowBlank="1" showErrorMessage="1" errorTitle="Invalid choice" error="Choose an item from the list" sqref="A2"><formula1>"One,Two"<\/formula1><\/dataValidation>/);
});

test('writeBuffer applies row styles to existing cells that only have default protection', async () => {
  const workbook = new Workbook();
  const worksheet = workbook.addWorksheet('Row Formatting');
  worksheet.columns = [{ header: 'First' }, { header: 'Second' }];
  worksheet.getRow(1).font = { bold: true };
  worksheet.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF245A81' } };

  const entries = await readEntries(await workbook.xlsx.writeBuffer());
  const sheet = entries.get('xl/worksheets/sheet1.xml');
  assert.match(sheet, /<c r="A1" s="1"/);
  assert.match(sheet, /<c r="B1" s="1"/);
});

test('writeBuffer hashes worksheet protection passwords with a salted SHA-512 hash', async () => {
  const workbook = new Workbook();
  workbook.addWorksheet('Protected').protection = { password: 'local-test-password' };
  const buffer = await workbook.xlsx.writeBuffer();
  const entries = await readEntries(buffer);
  const sheet = entries.get('xl/worksheets/sheet1.xml');
  assert.match(sheet, /algorithmName="SHA-512"/);
  assert.match(sheet, /hashValue="[A-Za-z0-9+/]{86}=="/);
  assert.match(sheet, /saltValue="[A-Za-z0-9+/]{22}=="/);
  assert.match(sheet, /spinCount="100000"/);

  const loaded = await new XlsxReader().readBuffer(buffer);
  const roundTripped = await readEntries(await loaded.xlsx.writeBuffer());
  assert.match(roundTripped.get('xl/worksheets/sheet1.xml'), /algorithmName="SHA-512"/);
});

test('XlsxReader round-trips workbook values, styles, and worksheet features', async () => {
  const source = new Workbook();
  const sheet = source.addWorksheet('Imported', { state: 'hidden' });
  sheet.columns = [{ header: 'Label', width: 18, hidden: true }, { header: 'Value' }];
  sheet.getCell(1, 1).font = { bold: true };
  sheet.getCell(2, 1).value = 'A & B';
  sheet.getCell(2, 2).value = 8.25;
  sheet.getCell(2, 2).numFmt = '0.00';
  sheet.getCell(3, 1).value = new Date('2025-02-03T00:00:00.000Z');
  sheet.getCell(3, 1).numFmt = 'm/d/yy';
  sheet.getCell(4, 1).value = { formula: '1+2', result: 3 };
  sheet.getCell(4, 2).value = { text: 'Docs', hyperlink: 'https://example.com/docs' };
  sheet.getCell(5, 1).dataValidation = { type: 'list', formulae: ['"One,Two"'], allowBlank: true };
  sheet.getCell(6, 1).value = { richText: [{ text: 'Formatted ', font: { bold: true } }, { text: 'text' }] };
  sheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: 5, column: 2 } };

  const buffer = await source.xlsx.writeBuffer();
  const loaded = await new XlsxReader().readBuffer(buffer);
  const imported = loaded.getWorksheet('Imported');
  assert.equal(imported.state, 'hidden');
  assert.equal(imported.getCell(2, 1).value, 'A & B');
  assert.equal(imported.getCell(2, 2).value, 8.25);
  assert.equal(imported.getCell(2, 2).numFmt, '0.00');
  assert.equal(imported.getCell(3, 1).value.toISOString(), '2025-02-03T00:00:00.000Z');
  assert.equal(imported.getCell(4, 1).value.formula, '1+2');
  assert.deepEqual(imported.getCell(4, 2).value, { text: 'Docs', hyperlink: 'https://example.com/docs' });
  assert.deepEqual(imported.getCell(6, 1).value, { richText: [{ text: 'Formatted ', font: { bold: true } }, { text: 'text' }] });
  assert.equal(imported.getCell(1, 1).font.bold, true);
  assert.equal(imported.getColumn(1).hidden, true);
  assert.equal(imported.autoFilter.to.row, 5);
  assert.equal(imported.dataValidations[0].validation.type, 'list');
});

test('XlsxReader enforces input size limits and rejects malformed archives', async () => {
  const reader = new XlsxReader();
  await assert.rejects(() => reader.readBuffer(new ArrayBuffer(2), {
    maxInputBytes: 1,
    maxEntries: 10,
    maxEntryUncompressedBytes: 100,
    maxTotalUncompressedBytes: 100,
    maxCompressionRatio: 10,
    maxWorksheets: 2,
    maxRows: 10,
    maxCells: 10,
    maxSharedStringBytes: 100,
  }), ResourceLimitError);
  await assert.rejects(() => reader.readBuffer(new ArrayBuffer(32)), InvalidWorkbookError);

  const workbook = new Workbook();
  workbook.addWorksheet('Data').addRow(['one', 'two']);
  const workbookBuffer = await workbook.xlsx.writeBuffer();
  await assert.rejects(
    () => reader.readBuffer(workbookBuffer, { ...DEFAULT_ARCHIVE_LIMITS, maxCells: 1 }),
    ResourceLimitError
  );
});

test('assertSafeXlsx validates ZIP metadata without extracting entries', async () => {
  const workbook = new Workbook();
  workbook.addWorksheet('Data').addRow(['safe workbook']);
  const buffer = await workbook.xlsx.writeBuffer();

  await assert.doesNotReject(() => assertSafeXlsx(buffer));
  await assert.rejects(
    () => assertSafeXlsx(buffer, { ...DEFAULT_ARCHIVE_LIMITS, maxTotalUncompressedBytes: 1 }),
    ResourceLimitError
  );
  await assert.rejects(() => assertSafeXlsx(new ArrayBuffer(32)), InvalidWorkbookError);
});

test('safe XML parser decodes XML entities and rejects DTDs, unknown entities, and malformed nesting', () => {
  const parsed = parseSafeXml('<root><value>A &amp; B</value></root>');
  assert.equal(parsed.children[0].text, 'A & B');
  assert.throws(() => parseSafeXml('<!DOCTYPE root [<!ENTITY x "unsafe">]><root/>'), /DTD and entity declarations/);
  assert.throws(() => parseSafeXml('<root>&external;</root>'), /invalid or unsupported entity/);
  assert.throws(() => parseSafeXml('<root><child></root>'), /mismatched closing tag/);
});
