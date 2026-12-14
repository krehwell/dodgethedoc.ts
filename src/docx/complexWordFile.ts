// Builds a Word file with the things the editor does not make itself: styles and a theme,
// tracked changes, a comment, an equation, a chart with its data, a list that goes on after
// other text, a table without lines, a text box, links written as fields with a bookmark to
// jump to, and a picture with the text around it. Used by complex.test.ts, and saved as samples/complex-word-file.docx with:
//   bun -e 'import("./src/docx/complexWordFile.ts").then(async (m) => Bun.write("samples/complex-word-file.docx", await m.wordFile()))'
import JSZip from "jszip";

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const run = (text: string, properties = "") => `<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const listItem = (text: string) => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${run(text)}</w:p>`;

export const FRACTION = "<m:oMathPara><m:oMath><m:f><m:num><m:r><m:t>a+1</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath></m:oMathPara>";
const CHART_DRAWING =
  '<w:drawing><wp:inline><wp:extent cx="3810000" cy="2286000"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
  '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId7"/></a:graphicData></a:graphic></wp:inline></w:drawing>';

// A text box the way Word writes it: the drawing, and a second copy for old versions.
const BOX_TEXT = `<w:txbxContent><w:p>${run("Side note")}</w:p></w:txbxContent>`;
const TEXT_BOX =
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="1905000" cy="571500"/>' +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  `<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:solidFill><a:srgbClr val="DDEBF7"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr><wps:txbx>${BOX_TEXT}</wps:txbx></wps:wsp>` +
  `</a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox>${BOX_TEXT}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent>`;
// A link the way Word writes one it made itself: a field with the address as its instruction.
const field = (instruction: string, shown: string) =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(shown)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const LINKS = `<w:p><w:bookmarkStart w:id="0" w:name="_GoBack"/><w:bookmarkEnd w:id="0"/><w:bookmarkStart w:id="1" w:name="start"/><w:bookmarkEnd w:id="1"/>${run("Go to ")}${field('HYPERLINK "https://example.com/a b" \\o "tip"', "the site")}${run(" or ")}<w:fldSimple w:instr=' HYPERLINK \\l "start" '>${run("back here")}</w:fldSimple></w:p>`;
// A picture on the right with the text tight around it, placed by a distance like Word does after a drag.
const FLOATING_PICTURE =
  '<w:drawing><wp:anchor behindDoc="0"><wp:positionH relativeFrom="column"><wp:posOffset>4000000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="952500" cy="952500"/><wp:wrapTight wrapText="bothSides"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rId8"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing>';
// One blue pixel.
const PIXEL = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPj/HwADBwIAMCbHYQAAAABJRU5ErkJggg==";
const cell = (text: string) => `<w:tc><w:p>${run(text)}</w:p></w:tc>`;

const DOCUMENT_XML = `<?xml version="1.0" encoding="UTF-8"?><w:document ${W}><w:body>
<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${run("Report")}</w:p>
<w:p>${run("kept ")}<w:ins w:id="1" w:author="Ana" w:date="2026-01-02T03:04:05Z">${run("added")}</w:ins><w:del w:id="2" w:author="Ben" w:date="2026-01-03T03:04:05Z"><w:r><w:delText>removed</w:delText></w:r></w:del><w:commentRangeStart w:id="5"/>${run("noted")}<w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r>${run("secret", "<w:vanish/>")}${run("shout", "<w:caps/>")}<w:r><w:sym w:font="Symbol" w:char="03B1"/></w:r></w:p>
${listItem("third")}
<w:p>${run("between")}</w:p>
${listItem("fourth")}
<w:p>${FRACTION}</w:p>
<w:p><w:r>${CHART_DRAWING}</w:r></w:p>
<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6"/></w:pBdr></w:pPr></w:p>
<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell("Name")}${cell("Ana")}</w:tr></w:tbl>
<w:p><w:r>${TEXT_BOX}</w:r></w:p>
${LINKS}
<w:p><w:r>${FLOATING_PICTURE}</w:r>${run("Text beside the picture.")}</w:p>
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="1440" w:right="1440"/><w:cols w:num="2"/></w:sectPr>
</w:body></w:document>`;

const STYLES_XML = `<w:styles ${W}>
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/><w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="200" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="240" w:after="0"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi"/><w:color w:val="2F5496"/><w:sz w:val="32"/></w:rPr></w:style>
</w:styles>`;

export const CHART_XML = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:barDir c:val="col"/><c:grouping c:val="clustered"/>
<c:ser><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>2025</c:v></c:pt></c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="1"><c:v>South</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>120</c:v></c:pt><c:pt idx="1"><c:v>80</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
<c:ser><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>2026</c:v></c:pt></c:strCache></c:strRef></c:tx><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>150</c:v></c:pt><c:pt idx="1"><c:v>95</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
</c:barChart></c:plotArea></c:chart></c:chartSpace>`;

export const SHEET = "the spreadsheet behind the chart";

export async function wordFile(): Promise<ArrayBuffer> {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/><Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>',
  );
  zip.file("word/document.xml", DOCUMENT_XML);
  zip.file(
    "word/_rels/document.xml.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="${OFFICE}/chart" Target="charts/chart1.xml"/><Relationship Id="rId8" Type="${OFFICE}/image" Target="media/image1.png"/></Relationships>`,
  );
  zip.file("word/media/image1.png", PIXEL, { base64: true });
  zip.file("word/styles.xml", STYLES_XML);
  zip.file(
    "word/theme/theme1.xml",
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme><a:majorFont><a:latin typeface="Cambria"/></a:majorFont><a:minorFont><a:latin typeface="Georgia"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>',
  );
  zip.file(
    "word/numbering.xml",
    `<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
  );
  zip.file("word/comments.xml", `<w:comments ${W}><w:comment w:id="5" w:author="Ana" w:date="2026-01-02T03:04:05.000Z"><w:p>${run("Is this right?")}</w:p></w:comment></w:comments>`);
  zip.file("word/charts/chart1.xml", CHART_XML);
  zip.file(
    "word/charts/_rels/chart1.xml.rels",
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${OFFICE}/package" Target="../embeddings/sheet1.xlsx"/></Relationships>`,
  );
  zip.file("word/embeddings/sheet1.xlsx", SHEET);
  return zip.generateAsync({ type: "arraybuffer" });
}
