// Minimal .xlsx writer: an uncompressed ZIP of XML parts. No dependencies, works offline.
const enc = new TextEncoder();
const table = Uint32Array.from({ length: 256 }, (_, n) => {
  for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1;
  return n >>> 0;
});
const crc32 = b => { let c = ~0; for (const x of b) c = table[(c ^ x) & 255] ^ (c >>> 8); return ~c >>> 0; };

function zip(files) {
  const parts = [], central = [];
  let offset = 0, centralSize = 0;
  for (const [name, text] of files) {
    const n = enc.encode(name), d = enc.encode(text), common = new DataView(new ArrayBuffer(26));
    common.setUint16(0, 20, true);
    common.setUint16(2, 0x800, true);
    common.setUint16(8, 0x21, true); // fixed valid DOS date: 1980-01-01
    common.setUint32(10, crc32(d), true);
    common.setUint32(14, d.length, true);
    common.setUint32(18, d.length, true);
    common.setUint16(22, n.length, true);
    const c = new Uint8Array(common.buffer);
    const tail = new DataView(new ArrayBuffer(14));
    tail.setUint32(10, offset, true);
    parts.push(Uint8Array.of(0x50, 0x4b, 3, 4), c, n, d);
    central.push(Uint8Array.of(0x50, 0x4b, 1, 2, 20, 0), c, new Uint8Array(tail.buffer), n);
    offset += 30 + n.length + d.length;
    centralSize += 46 + n.length;
  }
  const e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true);
  e.setUint16(8, files.length, true);
  e.setUint16(10, files.length, true);
  e.setUint32(12, centralSize, true);
  e.setUint32(16, offset, true);
  return new Blob([...parts, ...central, e.buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

const xml = s => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/g, '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
// Excel stores wall-clock dates as days since 1899-12-30.
const day = t => { const d = new Date(t); return Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) / 864e5 + 25569; };
const time = t => { const d = new Date(t); return (d.getHours() * 60 + d.getMinutes()) / 1440; };

export function lecturesToXlsx(lectures, title) {
  const str = (ref, v, s) => `<c r="${ref}" t="inlineStr" s="${s}"><is><t xml:space="preserve">${xml(v)}</t></is></c>`;
  const num = (ref, v, s) => `<c r="${ref}" s="${s}"><v>${v}</v></c>`;
  const rows = [
    `<row r="1" ht="28" customHeight="1">${str('A1', 'Lectures, ' + title, 7)}</row>`,
    `<row r="2" ht="22" customHeight="1">${['Date', 'Start Time', 'End Time', 'Duration', 'Topic', 'Class'].map((h, i) => str('ABCDEF'[i] + 2, h, 1)).join('')}</row>`,
  ];
  let total = 0;
  lectures.forEach((l, i) => {
    const r = i + 3, dur = (l.end - l.start) / 864e5;
    total += dur;
    rows.push(`<row r="${r}">${num('A' + r, day(l.start), 2)}${num('B' + r, time(l.start), 3)}${num('C' + r, time(l.end), 3)}${num('D' + r, dur, 4)}${str('E' + r, l.topic, 5)}${str('F' + r, l.className, 5)}</row>`);
  });
  const last = lectures.length + 2, t = last + 1;
  const blank = c => `<c r="${c}${t}" s="8"/>`;
  rows.push(`<row r="${t}" ht="22" customHeight="1">${str('A' + t, 'Total', 8)}${blank('B')}${blank('C')}<c r="D${t}" s="6"><f>SUM(D3:D${last})</f><v>${total}</v></c>${blank('E')}${blank('F')}</row>`);
  const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const pkg = 'http://schemas.openxmlformats.org/package/2006';
  const ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
  const xf = (fmt, font, fill, border, h = 'left', wrap = '') => `<xf numFmtId="${fmt}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="${h}" vertical="center"${wrap}/></xf>`;
  return zip([
    ['[Content_Types].xml', `${head}<Types xmlns="${pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${ct}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${ct}.styles+xml"/></Types>`],
    ['_rels/.rels', `${head}<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', `${head}<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets><sheet name="${xml(title)}" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'${xml(title)}'!$A$2:$F$${last}</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">'${xml(title)}'!$1:$2</definedName></definedNames></workbook>`],
    ['xl/_rels/workbook.xml.rels', `${head}<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml', `${head}<styleSheet xmlns="${ns}"><numFmts count="3"><numFmt numFmtId="164" formatCode="mm\\/dd\\/yy"/><numFmt numFmtId="165" formatCode="h:mm\\ AM/PM"/><numFmt numFmtId="166" formatCode="[h]:mm"/></numFmts><fonts count="4"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="16"/><name val="Calibri"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0B6B4F"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE8EFEB"/></patternFill></fill></fills><borders count="2"><border/><border><left style="thin"><color rgb="FFBFC8C4"/></left><right style="thin"><color rgb="FFBFC8C4"/></right><top style="thin"><color rgb="FFBFC8C4"/></top><bottom style="thin"><color rgb="FFBFC8C4"/></bottom></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="9">${xf(0, 0, 0, 0)}${xf(0, 1, 2, 1)}${xf(164, 0, 0, 1)}${xf(165, 0, 0, 1)}${xf(166, 0, 0, 1)}${xf(0, 0, 0, 1, 'left', ' wrapText="1"')}${xf(166, 2, 3, 1)}${xf(0, 3, 0, 0)}${xf(0, 2, 3, 1)}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
    ['xl/worksheets/sheet1.xml', `${head}<worksheet xmlns="${ns}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="4" width="14" customWidth="1"/><col min="5" max="5" width="40" customWidth="1"/><col min="6" max="6" width="18" customWidth="1"/></cols><sheetData>${rows.join('')}</sheetData><autoFilter ref="A2:F${last}"/><pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup paperSize="1" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>`],
  ]);
}
