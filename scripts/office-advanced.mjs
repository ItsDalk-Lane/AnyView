// Puts into the Office samples what their generators cannot express: a native
// chart with its workbook, a legacy picture, an embedded object and document
// protection. Everything here is synthetic and built from the published
// structures (ECMA-376), never from a real document.
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { configure, Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter } from '@zip.js/zip.js';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import ExcelJS from 'exceljs';

configure({ useWebWorkers: false });

const root = new URL('../tests/fixtures/source/', import.meta.url).pathname;
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const png = Buffer.from(
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
	'base64',
);

async function read(name) {
	const bytes = new Uint8Array(await readFile(join(root, name)));
	const parts = new Map();
	const reader = new ZipReader(new Uint8ArrayReader(bytes));
	for (const entry of await reader.getEntries()) {
		if (entry.directory) continue;
		parts.set(entry.filename, await entry.getData(new Uint8ArrayWriter()));
	}
	await reader.close();
	return parts;
}

async function write(name, parts) {
	const writer = new ZipWriter(new Uint8ArrayWriter());
	for (const [part, data] of parts) await writer.add(part, new Uint8ArrayReader(data));
	await writeFile(join(root, name), Buffer.from(await writer.close()));
}

const parse = (bytes) => new DOMParser().parseFromString(new TextDecoder().decode(bytes), 'text/xml');
const print = (doc) => {
	let text = new XMLSerializer().serializeToString(doc);
	if (!text.startsWith('<?xml')) text = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${text}`;
	return new TextEncoder().encode(text);
};
const put = (parts, name, doc) => parts.set(name, print(doc));
const all = (doc, namespace, local) => Array.from(doc.getElementsByTagNameNS(namespace, local));
const relationshipId = (doc) => {
	const taken = new Set(all(doc, REL, 'Relationship').map((one) => one.getAttribute('Id')));
	let number = 1;
	while (taken.has(`rId${number}`)) number += 1;
	return `rId${number}`;
};
const addRelationship = (doc, id, type, target) => {
	const relationship = doc.createElementNS(REL, 'Relationship');
	relationship.setAttribute('Id', id);
	relationship.setAttribute('Type', type);
	relationship.setAttribute('Target', target);
	doc.documentElement.appendChild(relationship);
};
const declare = (parts, entry) => {
	const name = '[Content_Types].xml';
	const doc = parse(parts.get(name));
	const element = doc.createElementNS(CT, 'partName' in entry ? 'Override' : 'Default');
	if ('partName' in entry) {
		element.setAttribute('PartName', `/${entry.partName}`);
		element.setAttribute('ContentType', entry.contentType);
	} else {
		element.setAttribute('Extension', entry.extension);
		element.setAttribute('ContentType', entry.contentType);
	}
	doc.documentElement.appendChild(element);
	put(parts, name, doc);
};

/** A small workbook whose first sheet holds a table of categories and one column of values. */
async function workbook(categories, name, values) {
	const book = new ExcelJS.Workbook();
	const sheet = book.addWorksheet('Sheet1');
	sheet.getCell('A1').value = '类别';
	sheet.getCell('B1').value = name;
	categories.forEach((category, index) => {
		sheet.getCell(`A${index + 2}`).value = category;
		sheet.getCell(`B${index + 2}`).value = values[index];
	});
	return new Uint8Array(await book.xlsx.writeBuffer());
}

/** A column chart with one series, in the structure Word writes for a chart that carries its own data. */
function chartSpace(title, seriesName, categories, values) {
	const point = (index, value) => `<c:pt idx="${index}"><c:v>${value}</c:v></c:pt>`;
	const last = categories.length + 1;
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="1"/></a:pPr><a:r><a:rPr lang="zh-CN" sz="1400" b="1"/><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${seriesName}</c:v></c:pt></c:strCache></c:strRef></c:tx><c:invertIfNegative val="0"/><c:cat><c:strRef><c:f>Sheet1!$A$2:$A$${last}</c:f><c:strCache><c:ptCount val="${categories.length}"/>${categories.map((category, index) => point(index, category)).join('')}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$B$2:$B$${last}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${values.length}"/>${values.map((value, index) => point(index, value)).join('')}</c:numCache></c:numRef></c:val></c:ser><c:gapWidth val="150"/><c:axId val="111111111"/><c:axId val="222222222"/></c:barChart><c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222222222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/><c:max val="${Math.max(...values) + 10}"/><c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="111111111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>`;
}

/** A paragraph that shows a chart in the text, as Word writes one that carries its own data. */
function chartParagraph(id) {
	const drawing = `<w:r xmlns:w="${W}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${R}"><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="5486400" cy="3200400"/><wp:effectExtent t="0" r="0" b="0" l="0"/><wp:docPr id="1001" name="图表 1"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="${id}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
	return parse(new TextEncoder().encode(`<w:p xmlns:w="${W}"><w:pPr><w:jc w:val="center"/></w:pPr>${drawing}</w:p>`)).documentElement;
}

/** The paragraph an element is in. */
function paragraphOf(element) {
	for (let node = element; node; node = node.parentNode) {
		if (node.localName === 'p' && node.namespaceURI === W) return node;
	}
	return null;
}

/** Adds the chart to the project sample, after its picture. */
async function addChart(parts) {
	const document = parse(parts.get('word/document.xml'));
	const rels = parse(parts.get('word/_rels/document.xml.rels'));
	const id = relationshipId(rels);
	addRelationship(rels, id, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart', 'charts/chart1.xml');
	put(parts, 'word/_rels/document.xml.rels', rels);
	const picture = paragraphOf(all(document, W, 'drawing')[0]);
	picture.parentNode.insertBefore(chartParagraph(id), picture.nextSibling);
	put(parts, 'word/document.xml', document);
	parts.set('word/charts/chart1.xml', new TextEncoder().encode(chartSpace('季度数量', '数量', ['甲', '乙'], [10, 20])));
	const chartRels = parse(new TextEncoder().encode(`<Relationships xmlns="${REL}"/>`));
	addRelationship(chartRels, 'rId1', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package', '../embeddings/Microsoft_Excel_Sheet1.xlsx');
	put(parts, 'word/charts/_rels/chart1.xml.rels', chartRels);
	parts.set('word/embeddings/Microsoft_Excel_Sheet1.xlsx', await workbook(['甲', '乙'], '数量', [10, 20]));
	declare(parts, { partName: 'word/charts/chart1.xml', contentType: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml' });
	declare(parts, { extension: 'xlsx', contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

/** Adds a legacy picture, an embedded object and document protection to the sample for what must be kept. */
async function addLegacy(parts) {
	const document = parse(parts.get('word/document.xml'));
	const rels = parse(parts.get('word/_rels/document.xml.rels'));
	const body = all(document, W, 'body')[0];
	const image = relationshipId(rels);
	addRelationship(rels, image, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', 'media/image1.png');
	const object = relationshipId(rels);
	addRelationship(rels, object, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject', 'embeddings/oleObject1.bin');
	put(parts, 'word/_rels/document.xml.rels', rels);
	const V = 'urn:schemas-microsoft-com:vml';
	const O = 'urn:schemas-microsoft-com:office:office';
	const last = body.lastChild;
	const legacy = parse(new TextEncoder().encode(`<w:p xmlns:w="${W}" xmlns:v="${V}" xmlns:o="${O}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:r><w:pict><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype><v:shape id="_x0000_s1026" type="#_x0000_t202" style="width:180pt;height:50pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>旧式文本框</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict><w:object w:dxaOrig="1219200" w:dyaOrig="609600"><v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixLineWidth 0"/><v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/><v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/></v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype><v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:96pt;height:48pt" o:ole=""><v:imagedata r:id="${image}" o:title=""/></v:shape><o:OLEObject Type="Embed" ProgID="Package" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_123456789" r:id="${object}"/></w:object></w:r></w:p>`));
	last.parentNode.insertBefore(legacy.documentElement, last);
	put(parts, 'word/document.xml', document);
	parts.set('word/media/image1.png', new Uint8Array(png));
	// The object is an opaque compound file: its bytes are never read here, only carried.
	const compound = new Uint8Array(512);
	compound.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
	parts.set('word/embeddings/oleObject1.bin', compound);
	declare(parts, { extension: 'png', contentType: 'image/png' });
	declare(parts, { extension: 'bin', contentType: 'application/vnd.openxmlformats-officedocument.oleObject' });
	const settings = parse(parts.get('word/settings.xml'));
	const protection = settings.createElementNS(W, 'w:documentProtection');
	protection.setAttributeNS(W, 'w:edit', 'readOnly');
	protection.setAttributeNS(W, 'w:enforcement', '1');
	const anchor = all(settings, W, 'defaultTabStop')[0] ?? all(settings, W, 'compat')[0] ?? null;
	settings.documentElement.insertBefore(protection, anchor);
	put(parts, 'word/settings.xml', settings);
}

const project = await read('项目.docx');
await addChart(project);
await write('项目.docx', project);

const keep = await read('保留.docx');
await addLegacy(keep);
await write('保留.docx', keep);

// A deck of the same three pages whose titles and bodies are placeholders of the master, with a master that has a title and a body
// placeholder of its own and two layouts: "标题和内容", which every page starts on, and "仅标题", which has no body to match the body
// of a page moved to it. The pages set no size, colour or place of their own: all of it comes down from the master. The generator
// writes a text box where a title is and no placeholder anywhere, so this is built from the published structures.
const PR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PP = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const AA = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const TITLE_BOX = [838200, 365125, 10515600, 1325563];
const BODY_BOX = [838200, 1825625, 10515600, 4608013];
const bullet = (mark) => `<a:buFont typeface="Arial" pitchFamily="34" charset="0"/><a:buChar char="${mark}"/>`;
const placeholder = (id, name, type, index, box, paragraphs) => parse(new TextEncoder().encode(
	`<p:sp xmlns:p="${PP}" xmlns:a="${AA}"><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="${type}"${index ? ` idx="${index}"` : ''}/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="${box[0]}" y="${box[1]}"/><a:ext cx="${box[2]}" cy="${box[3]}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs}</p:txBody></p:sp>`,
)).documentElement;
const text = (mark) => `<a:r><a:rPr lang="zh-CN"/><a:t>${mark}</a:t></a:r>`;
const master = await read('演示.pptx');
const masterDoc = parse(master.get('ppt/slideMasters/slideMaster1.xml'));
const background = parse(new TextEncoder().encode(`<p:bg xmlns:p="${PP}" xmlns:a="${AA}"><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`)).documentElement;
const masterTree = all(masterDoc, PP, 'spTree')[0];
masterTree.parentNode.insertBefore(background, masterTree);
masterTree.appendChild(placeholder(2, 'Title Placeholder 1', 'title', 0, TITLE_BOX, `<a:p>${text('单击编辑母版标题样式')}</a:p>`));
masterTree.appendChild(placeholder(3, 'Content Placeholder 2', 'obj', 1, BODY_BOX, `<a:p><a:pPr>${bullet('•')}</a:pPr>${text('单击编辑母版文本样式')}</a:p><a:p><a:pPr lvl="1">${bullet('–')}</a:pPr>${text('第二级')}</a:p><a:p><a:pPr lvl="2">${bullet('•')}</a:pPr>${text('第三级')}</a:p>`));
const masterList = all(masterDoc, PP, 'sldLayoutIdLst')[0];
const layoutIds = all(masterDoc, PP, 'sldLayoutId');
const secondId = masterList.ownerDocument.createElementNS(PP, 'p:sldLayoutId');
secondId.setAttribute('id', String(Math.max(...layoutIds.map((one) => Number(one.getAttribute('id')))) + 1));
secondId.setAttributeNS(PR, 'r:id', 'rId3');
masterList.appendChild(secondId);
put(master, 'ppt/slideMasters/slideMaster1.xml', masterDoc);
const masterRels = parse(master.get('ppt/slideMasters/_rels/slideMaster1.xml.rels'));
addRelationship(masterRels, 'rId3', `${PR}/slideLayout`, '../slideLayouts/slideLayout2.xml');
put(master, 'ppt/slideMasters/_rels/slideMaster1.xml.rels', masterRels);

const layout = (name, type) => parse(new TextEncoder().encode(
	`<p:sldLayout xmlns:a="${AA}" xmlns:r="${PR}" xmlns:p="${PP}"><p:cSld name="${name}"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`,
));
const first = layout('标题和内容');
all(first, PP, 'spTree')[0].appendChild(placeholder(2, 'Title', 'title', 0, TITLE_BOX, '<a:p><a:r><a:rPr lang="zh-CN"/><a:t>〖标题〗</a:t></a:r></a:p>'));
all(first, PP, 'spTree')[0].appendChild(placeholder(3, 'Content', 'obj', 1, BODY_BOX, '<a:p><a:r><a:rPr lang="zh-CN"/><a:t>〖内容〗</a:t></a:r></a:p>'));
put(master, 'ppt/slideLayouts/slideLayout1.xml', first);
const second = layout('仅标题');
all(second, PP, 'spTree')[0].appendChild(placeholder(2, 'Title', 'title', 0, TITLE_BOX, '<a:p><a:r><a:rPr lang="zh-CN"/><a:t>〖标题〗</a:t></a:r></a:p>'));
put(master, 'ppt/slideLayouts/slideLayout2.xml', second);
const secondRels = parse(new TextEncoder().encode(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`));
addRelationship(secondRels, 'rId1', `${PR}/slideMaster`, '../slideMasters/slideMaster1.xml');
put(master, 'ppt/slideLayouts/_rels/slideLayout2.xml.rels', secondRels);
declare(master, { partName: 'ppt/slideLayouts/slideLayout2.xml', contentType: 'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml' });

/** Makes the shape of the given number on a page a placeholder, and takes from it what the page set itself: its place, size and colour. */
const toPlaceholder = (doc, id, type, index, name) => {
	const shape = all(doc, PP, 'sp').find((one) => all(one, PP, 'cNvPr')[0].getAttribute('id') === String(id));
	all(shape, PP, 'cNvPr')[0].setAttribute('name', name);
	const ph = doc.createElementNS(PP, 'p:ph');
	ph.setAttribute('type', type);
	if (index) ph.setAttribute('idx', String(index));
	all(shape, PP, 'nvPr')[0].appendChild(ph);
	const own = all(shape, PP, 'spPr')[0];
	own.removeChild(all(own, AA, 'xfrm')[0]);
	for (const run of [...all(shape, AA, 'rPr'), ...all(shape, AA, 'endParaRPr')]) {
		run.removeAttribute('sz');
		for (const fill of all(run, AA, 'solidFill')) run.removeChild(fill);
	}
	if (type === 'obj') for (const paragraph of all(shape, AA, 'pPr')) if (all(paragraph, AA, 'buNone').length) paragraph.parentNode.removeChild(paragraph);
};
for (const [name, ids] of [['slide1.xml', [[2, 'title', 0, 'Title 1']]], ['slide2.xml', [[2, 'title', 0, 'Title 1'], [3, 'obj', 1, 'Content 2']]], ['slide3.xml', [[2, 'title', 0, 'Title 1']]]]) {
	const doc = parse(master.get(`ppt/slides/${name}`));
	for (const [id, type, index, placeholderName] of ids) toPlaceholder(doc, id, type, index, placeholderName);
	put(master, `ppt/slides/${name}`, doc);
}
await write('母版.pptx', master);

// A deck with the time tree of a slide and the transitions of slides, built from the published structures (ECMA-376) as PowerPoint writes
// them: on the first page the title fades in on a click for half a second, and the picture follows two tenths of a second later, flying in
// from the left; the second page changes by a fade, the third is pushed up and goes on by itself after three seconds.
const timing = (effects, builds) => `<p:timing xmlns:p="${PP}" xmlns:a="${AA}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${effects}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst>${builds}</p:bldLst></p:timing>`;
const visible = (id, spid, value) => `<p:set><p:cBhvr><p:cTn id="${id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${value}"/></p:to></p:set>`;
/** One effect as PowerPoint writes it under the click it belongs to: what starts it, how long it waits, and what it does. */
const effect = (id, spid, node, preset, kind, delay, body) => `<p:par><p:cTn id="${id}" presetID="${preset}" presetClass="${kind}" presetSubtype="0" fill="hold" grpId="0" nodeType="${node}"><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst><p:childTnLst>${body}</p:childTnLst></p:cTn></p:par>`;
const fade = (id, spid, node, delay) => effect(id, spid, node, 10, 'entr', delay, `${visible(id + 1, spid, 'visible')}<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="${id + 2}" dur="500"/><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cBhvr></p:animEffect>`);
const fly = (id, spid, node, delay) => effect(id, spid, node, 2, 'entr', delay, `${visible(id + 1, spid, 'visible')}<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="${id + 2}" dur="500" fill="hold"/><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_x-0.5"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav></p:tavLst></p:anim><p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="${id + 3}" dur="500" fill="hold"/><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav></p:tavLst></p:anim>`);
const click = (id, effects) => `<p:par><p:cTn id="${id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${id + 1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${effects}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
const animated = await read('演示.pptx');
const encode = (text) => new TextEncoder().encode(text);
const pageOne = parse(animated.get('ppt/slides/slide1.xml'));
pageOne.documentElement.appendChild(parse(encode(timing(click(3, `${fade(5, 2, 'clickEffect', 0)}${fly(8, 4, 'afterEffect', 700)}`), '<p:bldP spid="2" grpId="0" build="whole"/><p:bldP spid="4" grpId="0" build="whole"/>')), 'timing').documentElement);
put(animated, 'ppt/slides/slide1.xml', pageOne);
const pageTwo = parse(animated.get('ppt/slides/slide2.xml'));
pageTwo.documentElement.appendChild(parse(encode(`<p:transition xmlns:p="${PP}" xmlns:a="${AA}"><p:fade/></p:transition>`), 'transition').documentElement);
put(animated, 'ppt/slides/slide2.xml', pageTwo);
const pageThree = parse(animated.get('ppt/slides/slide3.xml'));
pageThree.documentElement.appendChild(parse(encode(`<p:transition xmlns:p="${PP}" xmlns:a="${AA}" spd="slow" advTm="3000"><p:push dir="u"/></p:transition>`), 'transition').documentElement);
put(animated, 'ppt/slides/slide3.xml', pageThree);
await write('动画.pptx', animated);

console.log(`advanced office fixtures written to ${root}`);
