// Builds small Office and OpenDocument files from hand-written XML for tests.
import zlib from 'node:zlib';
import { zipSync, strToU8 } from 'fflate';
import * as XLSX from 'xlsx';
import { createContext } from '../../src/parse/context.js';
import { parseInput } from '../../src/parse/dispatch.js';

export const NS = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  c: 'http://schemas.openxmlformats.org/drawingml/2006/chart',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
  dgm: 'http://schemas.openxmlformats.org/drawingml/2006/diagram',
  mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  wps: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
  rel: 'http://schemas.openxmlformats.org/package/2006/relationships',
  ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
};

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';

/** A test context: pictures are kept as they are, nested files parse normally. */
export function testContext(options = {}, limits, startedAt) {
  const prepareImage = async ({ bytes, mimeType }) => ({ mimeType, data: Buffer.from(bytes).subarray(0, 64) });
  return createContext({ prepareImage, parseInput, options, ...(limits ? { limits } : {}), ...(startedAt ? { startedAt } : {}) });
}

/** Parses bytes the way the sandbox does, with a fresh test context. */
export async function parseBytes(bytes, filename, { options = {}, contentType = '', path = '', limits, startedAt } = {}) {
  const ctx = testContext(options, limits, startedAt);
  const part = await parseInput(
    { bytes: Buffer.from(bytes), filename, contentType, path: '', select: path ? path.split('!/') : [], depth: 0 },
    ctx
  );
  return { ...part, notes: ctx.notes, images: ctx.images };
}

export function zip(files, level = 6) {
  const input = {};
  for (const [name, value] of Object.entries(files)) input[name] = [typeof value === 'string' ? strToU8(value) : value, { level }];
  return Buffer.from(zipSync(input));
}

export function rels(list) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS.rel}">${list
    .map(([id, type, target, external]) => `<Relationship Id="${id}" Type="${REL}${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`)
    .join('')}</Relationships>`;
}

export function contentTypes(overrides) {
  return `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="${NS.ct}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>${overrides
    .map(([part, type]) => `<Override PartName="${part}" ContentType="${type}"/>`)
    .join('')}</Types>`;
}

/** A PNG that is big enough not to count as a logo. Noise keeps it from compressing away. */
export function makePng(width = 200, height = 150, seed = 1) {
  let state = seed;
  const random = () => ((state = (state * 1103515245 + 12345) & 0x7fffffff) >> 16) & 0xff;
  const raw = Buffer.alloc((width * 3 + 1) * height);
  for (let y = 0; y < height; y += 1) {
    raw[y * (width * 3 + 1)] = 0;
    for (let x = 0; x < width * 3; x += 1) raw[y * (width * 3 + 1) + 1 + x] = random();
  }
  const chunk = (type, data) => {
    const length = Buffer.alloc(4);
    length.writeUInt32BE(data.length);
    const body = Buffer.concat([Buffer.from(type, 'latin1'), data]);
    const crc = Buffer.alloc(4);
    crc.writeUInt32BE(zlib.crc32(body) >>> 0);
    return Buffer.concat([length, body, crc]);
  };
  const header = Buffer.alloc(13);
  header.writeUInt32BE(width, 0);
  header.writeUInt32BE(height, 4);
  header[8] = 8;
  header[9] = 2;
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', header),
    chunk('IDAT', zlib.deflateSync(raw)),
    chunk('IEND', Buffer.alloc(0)),
  ]);
}

// ---------------------------------------------------------------- charts

export function chartXml({ title = 'Quarterly revenue', type = 'barChart', categories = ['Q1', 'Q2', 'Q3'], series = [['2025', [1200, 1350.5, 1500]], ['2026', [1450, 1600, 1725.25]]], format = '"$"#,##0.00' } = {}) {
  const strCache = (values) =>
    `<c:strCache><c:ptCount val="${values.length}"/>${values.map((value, index) => `<c:pt idx="${index}"><c:v>${value}</c:v></c:pt>`).join('')}</c:strCache>`;
  const numCache = (values) =>
    `<c:numCache><c:formatCode>${format.replace(/"/g, '&quot;')}</c:formatCode><c:ptCount val="${values.length}"/>${values.map((value, index) => `<c:pt idx="${index}"><c:v>${value}</c:v></c:pt>`).join('')}</c:numCache>`;
  const ser = series
    .map(
      ([name, values], index) =>
        `<c:ser><c:idx val="${index}"/><c:order val="${index}"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f>${strCache([name])}</c:strRef></c:tx><c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f>${strCache(categories)}</c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f>${numCache(values)}</c:numRef></c:val></c:ser>`
    )
    .join('');
  return `<?xml version="1.0" encoding="UTF-8"?><c:chartSpace xmlns:c="${NS.c}" xmlns:a="${NS.a}" xmlns:r="${NS.r}"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:${type}><c:barDir val="col"/><c:grouping val="clustered"/>${ser}</c:${type}><c:catAx><c:axId val="1"/><c:title><c:tx><c:rich><a:p><a:r><a:t>Quarter</a:t></a:r></a:p></c:rich></c:tx></c:title></c:catAx><c:valAx><c:axId val="2"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`;
}

// ---------------------------------------------------------------- docx

const p = (text, style) =>
  `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const listItem = (text, numId, level = 0) =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${numId}"/></w:numPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (text, extra = '') => `<w:tc><w:tcPr>${extra}</w:tcPr>${p(text)}</w:tc>`;

export function buildDocx({ bodyXml, extraFiles = {} } = {}) {
  const picture = `<w:r><w:drawing><wp:inline><wp:docPr id="1" name="Picture 1" descr="Sales floor photo"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  const chart = `<w:p><w:r><w:drawing><wp:inline><wp:docPr id="2" name="Chart 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
  const textBox = `<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><wp:docPr id="3" name="Text Box 1"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:txbx><w:txbxContent>${p('Callout: shipping resumes Monday')}</w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><w:t>Callout: shipping resumes Monday</w:t></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>`;
  const body =
    bodyXml ??
    [
      p('Quarterly Report', 'Title'),
      p('Overview', 'Heading1'),
      `<w:p><w:r><w:t xml:space="preserve">Example Corp grew in every region</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:t xml:space="preserve">. Revenue rose </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> MERGEFIELD Rate </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>12%</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>.</w:t></w:r><w:r><w:commentReference w:id="0"/></w:r></w:p>`,
      `<w:p><w:del w:id="9"><w:r><w:delText>Deleted words</w:delText></w:r></w:del><w:ins w:id="10"><w:r><w:t>Inserted words</w:t></w:r></w:ins></w:p>`,
      p('Regions', 'Heading2'),
      listItem('North', 1),
      listItem('South', 1),
      listItem('Coastal towns', 1, 1),
      listItem('First step', 2),
      listItem('Second step', 2),
      `<w:tbl><w:tr>${cell('Region')}${cell('Q1')}${cell('Q2')}</w:tr><w:tr>${cell('North')}${cell('1,200')}${cell('1,350')}</w:tr><w:tr>${cell('Total | all', '<w:gridSpan w:val="2"/>')}${cell('2,550')}</w:tr></w:tbl>`,
      `<w:p>${picture}</w:p>`,
      chart,
      textBox,
      `<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:footerReference w:type="default" r:id="rIdFooter"/></w:sectPr>`,
    ].join('');

  const document = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${NS.w}" xmlns:r="${NS.r}" xmlns:a="${NS.a}" xmlns:wp="${NS.wp}" xmlns:pic="${NS.pic}" xmlns:c="${NS.c}" xmlns:mc="${NS.mc}" xmlns:wps="${NS.wps}"><w:body>${body}</w:body></w:document>`;
  const styles = `<?xml version="1.0" encoding="UTF-8"?><w:styles xmlns:w="${NS.w}"><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Heading1"/></w:style></w:styles>`;
  const numbering = `<?xml version="1.0" encoding="UTF-8"?><w:numbering xmlns:w="${NS.w}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl><w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>`;
  const footnotes = `<?xml version="1.0" encoding="UTF-8"?><w:footnotes xmlns:w="${NS.w}"><w:footnote w:type="separator" w:id="0"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Figures are unaudited.</w:t></w:r></w:p></w:footnote></w:footnotes>`;
  const comments = `<?xml version="1.0" encoding="UTF-8"?><w:comments xmlns:w="${NS.w}"><w:comment w:id="0" w:author="Alice Example"><w:p><w:r><w:t>Please check this number.</w:t></w:r></w:p></w:comment></w:comments>`;
  const header = `<?xml version="1.0" encoding="UTF-8"?><w:hdr xmlns:w="${NS.w}">${p('Example Corp - Internal')}</w:hdr>`;
  const footer = `<?xml version="1.0" encoding="UTF-8"?><w:ftr xmlns:w="${NS.w}"><w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>`;

  return zip({
    '[Content_Types].xml': contentTypes([['/word/document.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml']]),
    '_rels/.rels': rels([['rId1', 'officeDocument', 'word/document.xml']]),
    'word/document.xml': document,
    'word/_rels/document.xml.rels': rels([
      ['rIdStyles', 'styles', 'styles.xml'],
      ['rIdNum', 'numbering', 'numbering.xml'],
      ['rIdFoot', 'footnotes', 'footnotes.xml'],
      ['rIdComments', 'comments', 'comments.xml'],
      ['rIdHeader', 'header', 'header1.xml'],
      ['rIdFooter', 'footer', 'footer1.xml'],
      ['rIdImg', 'image', 'media/image1.png'],
      ['rIdChart', 'chart', 'charts/chart1.xml'],
      ['rIdLink', 'hyperlink', 'https://example.com/tracker.png', true],
    ]),
    'word/styles.xml': styles,
    'word/numbering.xml': numbering,
    'word/footnotes.xml': footnotes,
    'word/comments.xml': comments,
    'word/header1.xml': header,
    'word/footer1.xml': footer,
    'word/media/image1.png': makePng(200, 150, 7),
    'word/charts/chart1.xml': chartXml(),
    ...extraFiles,
  });
}

// ---------------------------------------------------------------- pptx

const sp = (text, { ph, x = 0, y = 0, bullets = false } = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Shape"/><p:cNvSpPr/><p:nvPr>${ph ? `<p:ph${ph === 'body' ? '' : ` type="${ph}"`}/>` : ''}</p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="100" cy="100"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/>${[]
    .concat(text)
    .map((line) => {
      const [content, level] = Array.isArray(line) ? line : [line, 0];
      return `<a:p>${level ? `<a:pPr lvl="${level}"/>` : bullets ? '' : ''}<a:r><a:rPr lang="en-US"/><a:t>${content}</a:t></a:r></a:p>`;
    })
    .join('')}</p:txBody></p:sp>`;

function slideXml(shapes, { hidden = false } = {}) {
  return `<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:p="${NS.p}" xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:c="${NS.c}" xmlns:dgm="${NS.dgm}"${hidden ? ' show="0"' : ''}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes.join('')}</p:spTree></p:cSld></p:sld>`;
}

const graphicFrame = (inner, uri, y = 2000000) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Frame"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="${y}"/><a:ext cx="10" cy="10"/></p:xfrm><a:graphic><a:graphicData uri="${uri}">${inner}</a:graphicData></a:graphic></p:graphicFrame>`;

export function buildPptx() {
  const tableCell = (text) => `<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></a:txBody></a:tc>`;
  const table = graphicFrame(
    `<a:tbl><a:tr h="1">${tableCell('Store')}${tableCell('Visits')}</a:tr><a:tr h="1">${tableCell('Downtown')}${tableCell('1,024')}</a:tr></a:tbl>`,
    'http://schemas.openxmlformats.org/drawingml/2006/table'
  );
  const chart = graphicFrame(`<c:chart r:id="rIdChart"/>`, 'http://schemas.openxmlformats.org/drawingml/2006/chart', 3000000);
  const smartArt = graphicFrame(`<dgm:relIds r:dm="rIdDm" r:lo="rIdLo" r:qs="rIdQs" r:cs="rIdCs"/>`, 'http://schemas.openxmlformats.org/drawingml/2006/diagram', 4000000);
  const pic = `<p:pic><p:nvPicPr><p:cNvPr id="7" name="Picture" descr="Store front"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdImg"/></p:blipFill><p:spPr/></p:pic>`;

  // File names are in a different order than the slides, on purpose.
  const slideA = slideXml([
    sp(['Revenue grew in every store', ['Downtown led the growth', 1]], { ph: 'body', y: 1500000 }),
    sp('Results 2026', { ph: 'title', y: 300000 }),
    sp('Side note in a text box', { x: 5000000, y: 900000 }),
    chart,
  ]);
  const slideB = slideXml([sp('Agenda', { ph: 'ctrTitle' }), sp(['Welcome', 'Numbers', 'Next steps'], { ph: 'body', y: 1000000 }), pic]);
  const slideC = slideXml([sp('Store table', { ph: 'title' }), table, smartArt]);
  const slideD = slideXml([sp('Backup slide', { ph: 'title' }), sp('Not shown in the show', { y: 1000000 })], { hidden: true });

  const presentation = `<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:p="${NS.p}" xmlns:r="${NS.r}"><p:sldIdLst><p:sldId id="256" r:id="rId3"/><p:sldId id="257" r:id="rId1"/><p:sldId id="258" r:id="rId2"/><p:sldId id="259" r:id="rId4"/></p:sldIdLst></p:presentation>`;
  const notes = `<?xml version="1.0" encoding="UTF-8"?><p:notes xmlns:p="${NS.p}" xmlns:a="${NS.a}"><p:cSld><p:spTree>${sp('1', { ph: 'sldNum' })}${sp('Mention the new store opening.', { ph: 'body' })}</p:spTree></p:cSld></p:notes>`;
  const diagram = `<?xml version="1.0" encoding="UTF-8"?><dgm:dataModel xmlns:dgm="${NS.dgm}" xmlns:a="${NS.a}"><dgm:ptLst><dgm:pt modelId="0" type="doc"/><dgm:pt modelId="1"><dgm:t><a:p><a:r><a:t>Plan</a:t></a:r></a:p></dgm:t></dgm:pt><dgm:pt modelId="2"><dgm:t><a:p><a:r><a:t>Build</a:t></a:r></a:p></dgm:t></dgm:pt><dgm:pt modelId="3"><dgm:t><a:p><a:r><a:t>Test the build</a:t></a:r></a:p></dgm:t></dgm:pt><dgm:pt modelId="9" type="parTrans"/></dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="10" srcId="0" destId="1" srcOrd="0"/><dgm:cxn modelId="11" srcId="0" destId="2" srcOrd="1"/><dgm:cxn modelId="12" srcId="2" destId="3" srcOrd="0"/></dgm:cxnLst></dgm:dataModel>`;

  return zip({
    '[Content_Types].xml': contentTypes([['/ppt/presentation.xml', 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml']]),
    '_rels/.rels': rels([['rId1', 'officeDocument', 'ppt/presentation.xml']]),
    'ppt/presentation.xml': presentation,
    'ppt/_rels/presentation.xml.rels': rels([
      ['rId1', 'slide', 'slides/slide1.xml'],
      ['rId2', 'slide', 'slides/slide2.xml'],
      ['rId3', 'slide', 'slides/slide3.xml'],
      ['rId4', 'slide', 'slides/slide4.xml'],
    ]),
    'ppt/slides/slide3.xml': slideB,
    'ppt/slides/slide1.xml': slideA,
    'ppt/slides/slide2.xml': slideC,
    'ppt/slides/slide4.xml': slideD,
    'ppt/slides/_rels/slide1.xml.rels': rels([
      ['rIdChart', 'chart', '../charts/chart1.xml'],
      ['rIdNotes', 'notesSlide', '../notesSlides/notesSlide1.xml'],
    ]),
    'ppt/slides/_rels/slide3.xml.rels': rels([['rIdImg', 'image', '../media/image1.png']]),
    'ppt/slides/_rels/slide2.xml.rels': rels([['rIdDm', 'diagramData', '../diagrams/data1.xml']]),
    'ppt/notesSlides/notesSlide1.xml': notes,
    'ppt/charts/chart1.xml': chartXml({ title: 'Revenue by quarter' }),
    'ppt/diagrams/data1.xml': diagram,
    'ppt/media/image1.png': makePng(240, 160, 3),
  });
}

// ---------------------------------------------------------------- spreadsheets

export function buildWorkbook() {
  const workbook = XLSX.utils.book_new();
  const sheet = XLSX.utils.aoa_to_sheet([
    ['Item', 'Date', 'Share', 'Price', 'Total'],
    ['Widget', 46023, 0.125, 19.5, 39],
    ['Gadget', 46024, 0.5, 1234.5, 2469],
  ]);
  for (const row of [2, 3]) {
    sheet[`B${row}`].z = 'yyyy-mm-dd';
    sheet[`C${row}`].z = '0.0%';
    sheet[`D${row}`].z = '"$"#,##0.00';
    sheet[`E${row}`] = { t: 'n', v: row === 2 ? 39 : 2469, f: `D${row}*2`, z: '#,##0' };
  }
  XLSX.utils.book_append_sheet(workbook, sheet, 'Sales');
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([['secret', 'value'], ['key', 42]]), 'Lookup');
  const empty = XLSX.utils.aoa_to_sheet([[], [null, null, 'Offset cell']]);
  XLSX.utils.book_append_sheet(workbook, empty, 'Offset');
  workbook.Workbook = { Sheets: [{ Hidden: 0 }, { Hidden: 1 }, { Hidden: 0 }] };
  return workbook;
}

export function buildSheet(bookType) {
  return Buffer.from(XLSX.write(buildWorkbook(), { type: 'buffer', bookType }));
}

// ---------------------------------------------------------------- OpenDocument

const ODF_NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/"';

function odf(mimetype, body, extra = {}) {
  return zip({
    mimetype,
    'content.xml': `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${ODF_NS}><office:body>${body}</office:body></office:document-content>`,
    'META-INF/manifest.xml': '<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
    ...extra,
  }, 0);
}

/** A spreadsheet laid out the way office suites write it: the shown text sits next to the value. */
export function buildOds() {
  const cell = (value, shown = value, type = 'string') =>
    type === 'string'
      ? `<table:table-cell office:value-type="string"><text:p>${shown}</text:p></table:table-cell>`
      : `<table:table-cell office:value-type="${type}" ${type === 'date' ? `office:date-value="${value}"` : `office:value="${value}"`}><text:p>${shown}</text:p></table:table-cell>`;
  const row = (...cells) => `<table:table-row>${cells.join('')}</table:table-row>`;
  const styles = '<office:automatic-styles><style:style style:name="hiddenTable" style:family="table"><style:table-properties table:display="false"/></style:style></office:automatic-styles>';
  const body = `<office:spreadsheet><table:table table:name="Sales">${row(cell('Item'), cell('Date'), cell('Share'), cell('Price'), cell('Total'))}${row(
    cell('Widget'),
    cell('2026-01-01', '2026-01-01', 'date'),
    cell('0.125', '12.5%', 'percentage'),
    cell('19.5', '$19.50', 'currency'),
    `<table:table-cell table:formula="of:=[.D2]*2" office:value-type="float" office:value="39"><text:p>39</text:p></table:table-cell>`
  )}<table:table-row table:number-rows-repeated="1048570"><table:table-cell table:number-columns-repeated="1024"/></table:table-row></table:table><table:table table:name="Lookup" table:style-name="hiddenTable">${row(cell('secret'), cell('value'))}</table:table></office:spreadsheet>`;
  return zip({
    mimetype: 'application/vnd.oasis.opendocument.spreadsheet',
    'content.xml': `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${ODF_NS} xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" office:version="1.2">${styles}<office:body>${body}</office:body></office:document-content>`,
    'META-INF/manifest.xml': '<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
  });
}

export function buildOdt() {
  return odf(
    'application/vnd.oasis.opendocument.text',
    `<office:text><text:h text:outline-level="1">Meeting notes</text:h><text:p>Attendees agreed<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>By a show of hands.</text:p></text:note-body></text:note> on the plan.<text:s text:c="2"/>Done.</text:p><text:list><text:list-item><text:p>Book the venue</text:p></text:list-item><text:list-item><text:p>Send invites</text:p><text:list><text:list-item><text:p>Partners first</text:p></text:list-item></text:list></text:list-item></text:list><table:table table:name="T1"><table:table-row><table:table-cell><text:p>Task</text:p></table:table-cell><table:table-cell><text:p>Owner</text:p></table:table-cell><table:table-cell table:number-columns-repeated="16000"/></table:table-row><table:table-row><table:table-cell><text:p>Venue</text:p></table:table-cell><table:table-cell><text:p>alice@example.com</text:p></table:table-cell></table:table-row><table:table-row table:number-rows-repeated="1000000"><table:table-cell table:number-columns-repeated="1024"/></table:table-row></table:table><text:p><draw:frame><draw:image xlink:href="Pictures/photo.png"/></draw:frame><draw:frame><draw:image xlink:href="https://example.com/remote.png"/></draw:frame></text:p></office:text>`,
    { 'Pictures/photo.png': makePng(160, 160, 11) }
  );
}

export function buildOdp() {
  return odf(
    'application/vnd.oasis.opendocument.presentation',
    `<office:presentation><draw:page draw:name="page1"><draw:frame presentation:class="outline"><draw:text-box><text:list><text:list-item><text:p>First point</text:p></text:list-item></text:list></draw:text-box></draw:frame><draw:frame presentation:class="title"><draw:text-box><text:p>Kickoff</text:p></draw:text-box></draw:frame><presentation:notes><draw:frame><draw:text-box><text:p>Speak slowly.</text:p></draw:text-box></draw:frame></presentation:notes></draw:page><draw:page draw:name="page2"><draw:frame presentation:class="title"><draw:text-box><text:p>Wrap-up</text:p></draw:text-box></draw:frame></draw:page></office:presentation>`
  );
}
