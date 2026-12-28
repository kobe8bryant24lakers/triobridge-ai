import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import pptxgen from 'pptxgenjs';
import { TEST_ID } from './config.mjs';
import { MARKER } from './marker.ts';

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC = 'http://schemas.openxmlformats.org/officeDocument/2006';
const WEB = 'http://schemas.microsoft.com/office';
const escape = (text) => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const rels = (...all) =>
  `${HEAD}<Relationships xmlns="${RELS}">${all
    .map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`)
    .join('')}</Relationships>`;
const pack = (parts) =>
  zipSync(Object.fromEntries(Object.entries(parts).map(([name, text]) => [name, strToU8(text)])));

/** Lets a file open the test pane by itself: Microsoft's "automatically open a task pane". */
export function withPane(bytes, folder) {
  const parts = unzipSync(bytes);
  const at = `${folder}/webextensions`;
  const edit = (name, change) => (parts[name] = strToU8(change(strFromU8(parts[name]))));
  parts[`${at}/webextension1.xml`] = strToU8(
    `${HEAD}<we:webextension xmlns:we="${WEB}/webextensions/webextension/2010/11" id="{8E4B8C0C-52C5-4E1B-8B0D-6B8E0B3F6A21}"><we:reference id="${TEST_ID}" version="1.0.0.0" store="developer" storeType="Registry"/><we:alternateReferences/><we:properties><we:property name="Office.AutoShowTaskpaneWithDocument" value="true"/></we:properties><we:bindings/><we:snapshot xmlns:r="${DOC}/relationships"/></we:webextension>`,
  );
  parts[`${at}/taskpanes.xml`] = strToU8(
    `${HEAD}<wetp:taskpanes xmlns:wetp="${WEB}/webextensions/taskpanes/2010/11"><wetp:taskpane dockstate="right" visibility="1" width="350" row="4"><wetp:webextensionref xmlns:r="${DOC}/relationships" r:id="rId1"/></wetp:taskpane></wetp:taskpanes>`,
  );
  parts[`${at}/_rels/taskpanes.xml.rels`] = strToU8(
    rels(['rId1', `${WEB}/2011/relationships/webextension`, 'webextension1.xml']),
  );
  edit('_rels/.rels', (xml) =>
    xml.replace(
      '</Relationships>',
      `<Relationship Id="rIdPane" Type="${WEB}/2011/relationships/webextensiontaskpanes" Target="${at}/taskpanes.xml"/></Relationships>`,
    ),
  );
  edit('[Content_Types].xml', (xml) =>
    xml.replace(
      '</Types>',
      `<Override PartName="/${at}/taskpanes.xml" ContentType="application/vnd.ms-office.webextensiontaskpanes+xml"/><Override PartName="/${at}/webextension1.xml" ContentType="application/vnd.ms-office.webextension+xml"/></Types>`,
    ),
  );
  return zipSync(parts);
}

const types = (...overrides) =>
  `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides
    .map(
      ([part, type]) =>
        `<Override PartName="${part}" ContentType="application/vnd.openxmlformats-officedocument.${type}+xml"/>`,
    )
    .join('')}</Types>`;

/** A document with headings, paragraphs and a table. All of it is made up. */
export function wordFile() {
  const run = (text) => `<w:r><w:t xml:space="preserve">${escape(text)}</w:t></w:r>`;
  const say = (text, style) =>
    `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}${run(text)}</w:p>`;
  const cell = (text) =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${say(text)}</w:tc>`;
  const rows = [
    ['Store', 'Revenue'],
    ['North', '12'],
    ['South', '15'],
  ];
  const text = [
    say(MARKER, 'Title'),
    say('Background', 'Heading1'),
    say('The client opened three stores in 2025. Each client visit is logged by the staffs.'),
    say('The customer survey had 142 answers, and 92% was positive.'),
    say('Plan', 'Heading1'),
    say('We will open a fourth store in May. The customer gets a card on the first visit.'),
    `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.map((row) => `<w:tr>${row.map(cell).join('')}</w:tr>`).join('')}</w:tbl>`,
    say('Risks'),
    say('Rent may rise by 5% next year.'),
  ].join('');
  const style = (id, name, size, level) =>
    `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:qFormat/>${level === undefined ? '' : `<w:pPr><w:outlineLvl w:val="${level}"/></w:pPr>`}<w:rPr><w:b/><w:sz w:val="${size}"/></w:rPr></w:style>`;
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  return pack({
    '[Content_Types].xml': types(
      ['/word/document.xml', 'wordprocessingml.document.main'],
      ['/word/styles.xml', 'wordprocessingml.styles'],
    ),
    '_rels/.rels': rels(['rId1', `${DOC}/relationships/officeDocument`, 'word/document.xml']),
    'word/_rels/document.xml.rels': rels(['rId1', `${DOC}/relationships/styles`, 'styles.xml']),
    'word/document.xml': `${HEAD}<w:document ${W}><w:body>${text}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`,
    'word/styles.xml': `${HEAD}<w:styles ${W}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>${style('Title', 'Title', 40)}${style('Heading1', 'heading 1', 30, 0)}${style('Heading2', 'heading 2', 26, 1)}</w:styles>`,
  });
}

/** A workbook of made-up sales with two date formats and a duplicate row, and a second sheet. */
export function excelFile() {
  const sheet = (rows) =>
    `${HEAD}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows
      .map(
        (row, r) =>
          `<row r="${r + 1}">${row
            .map((value, c) => {
              const at = `${String.fromCharCode(65 + c)}${r + 1}`;
              if (typeof value === 'number') return `<c r="${at}"><v>${value}</v></c>`;
              if (value.startsWith('=')) return `<c r="${at}"><f>${escape(value.slice(1))}</f></c>`;
              return `<c r="${at}" t="inlineStr"><is><t>${escape(value)}</t></is></c>`;
            })
            .join('')}</row>`,
      )
      .join('')}</sheetData></worksheet>`;
  const sales = [
    [MARKER, '', '', ''],
    ['Date', 'Store', 'Cost', 'Revenue'],
    ['2026-01-05', 'North', 6, 10],
    ['1/6/26', 'South', 7, 12],
    ['1/6/26', 'South', 7, 12],
    ['2026-02-03', 'North', 8, 15],
    ['2026-02-09', 'South', 9, 14],
  ];
  const targets = [
    ['Store', 'Target', 'Sold'],
    ['North', 30, '=SUMIF(Sales!B3:B7,A2,Sales!D3:D7)'],
    ['South', 40, '=SUMIF(Sales!B3:B7,A3,Sales!D3:D7)'],
  ];
  const X = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
  return pack({
    '[Content_Types].xml': types(
      ['/xl/workbook.xml', 'spreadsheetml.sheet.main'],
      ['/xl/worksheets/sheet1.xml', 'spreadsheetml.worksheet'],
      ['/xl/worksheets/sheet2.xml', 'spreadsheetml.worksheet'],
      ['/xl/styles.xml', 'spreadsheetml.styles'],
    ),
    '_rels/.rels': rels(['rId1', `${DOC}/relationships/officeDocument`, 'xl/workbook.xml']),
    'xl/_rels/workbook.xml.rels': rels(
      ['rId1', `${DOC}/relationships/worksheet`, 'worksheets/sheet1.xml'],
      ['rId2', `${DOC}/relationships/worksheet`, 'worksheets/sheet2.xml'],
      ['rId3', `${DOC}/relationships/styles`, 'styles.xml'],
    ),
    'xl/workbook.xml': `${HEAD}<workbook ${X} xmlns:r="${DOC}/relationships"><sheets><sheet name="Sales" sheetId="1" r:id="rId1"/><sheet name="Targets" sheetId="2" r:id="rId2"/></sheets></workbook>`,
    'xl/worksheets/sheet1.xml': sheet(sales),
    'xl/worksheets/sheet2.xml': sheet(targets),
    'xl/styles.xml': `${HEAD}<styleSheet ${X}><fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf/></cellXfs></styleSheet>`,
  });
}

/** Six slides of made-up business: a title, dense text, boxes, a table and two plain ones. */
export async function powerPointFile() {
  const deck = new pptxgen();
  deck.layout = 'LAYOUT_WIDE';
  const slide = (title) => {
    const made = deck.addSlide();
    made.addText(title, {
      x: 0.6,
      y: 0.3,
      w: 12,
      h: 0.7,
      fontSize: 28,
      bold: true,
      fontFace: 'Arial',
      color: '18202F',
      objectName: 'Title',
    });
    return made;
  };
  slide(MARKER);
  const dense = slide('Quarter three');
  dense.addText(
    Array.from(
      { length: 9 },
      (_, i) => `Line ${i + 1}: revenue was ${10 + i} and cost ${5 + i}, a little more than before`,
    ).join('\n'),
    {
      x: 0.6,
      y: 1.2,
      w: 12,
      h: 5.5,
      fontSize: 16,
      fontFace: 'Arial',
      color: '404040',
      objectName: 'Body',
    },
  );
  const boxes = slide('Three boxes');
  for (const n of [0, 1, 2])
    boxes.addText(`Box ${n + 1}`, {
      shape: 'rect',
      x: 0.6 + n * 4,
      y: 2,
      w: 3.6,
      h: 2,
      fontSize: 18,
      fontFace: 'Arial',
      color: '333333',
      fill: { color: 'F3F6FC' },
      line: { color: '2447A8', width: 1 },
      objectName: 'Box',
    });
  slide('Stores').addTable(
    [
      ['Store', 'Revenue'],
      ['North', '25'],
      ['South', '26'],
    ],
    { x: 0.6, y: 1.5, w: 8, fontSize: 16, fontFace: 'Arial' },
  );
  slide('Plan').addText('Open a fourth store in May', {
    x: 0.6,
    y: 1.5,
    w: 12,
    h: 1,
    fontSize: 20,
    fontFace: 'Arial',
    color: '404040',
    objectName: 'Body',
  });
  slide('Thanks');
  return new Uint8Array(await deck.write({ outputType: 'arraybuffer' }));
}
