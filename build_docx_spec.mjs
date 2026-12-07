
import fs from "node:fs";
import zlib from "node:zlib";

const OUT = "D:\\Users\\Administrator\\Desktop\\网络\\服务器与AI算力资源申请（规格表v2）.docx";

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
  return t;
})();
const crc32 = (b) => { let c = 0xffffffff; for (let i = 0; i < b.length; i++) c = CRC_TABLE[(c ^ b[i]) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
function zip(files) {
  const locals = [], centrals = [];
  let offset = 0;
  const time = (12 << 11), date = ((2026 - 1980) << 9) | (10 << 5) | 31;
  for (const f of files) {
    const nb = Buffer.from(f.name, "utf8");
    const data = Buffer.from(f.data, "utf8");
    const comp = zlib.deflateRawSync(data, { level: 9 });
    const crc = crc32(data);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0); lh.writeUInt16LE(20, 4); lh.writeUInt16LE(0x0800, 6);
    lh.writeUInt16LE(8, 8); lh.writeUInt16LE(time, 10); lh.writeUInt16LE(date, 12);
    lh.writeUInt32LE(crc, 14); lh.writeUInt32LE(comp.length, 18); lh.writeUInt32LE(data.length, 22);
    lh.writeUInt16LE(nb.length, 26);
    locals.push(lh, nb, comp);
    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0); ch.writeUInt16LE(20, 4); ch.writeUInt16LE(20, 6);
    ch.writeUInt16LE(0x0800, 8); ch.writeUInt16LE(8, 10); ch.writeUInt16LE(time, 12);
    ch.writeUInt16LE(date, 14); ch.writeUInt32LE(crc, 16); ch.writeUInt32LE(comp.length, 20);
    ch.writeUInt32LE(data.length, 24); ch.writeUInt16LE(nb.length, 28);
    ch.writeUInt32LE(offset, 42);
    centrals.push(ch, nb);
    offset += lh.length + nb.length + comp.length;
  }
  const cd = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0); eocd.writeUInt16LE(files.length, 8); eocd.writeUInt16LE(files.length, 10);
  eocd.writeUInt32LE(cd.length, 12); eocd.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, cd, eocd]);
}

const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const ORDER = {
  pPr: ["pStyle","keepNext","keepLines","pageBreakBefore","widowControl","numPr","pBdr","shd","tabs","suppressAutoHyphens","kinsoku","wordWrap","overflowPunct","topLinePunct","autoSpaceDE","autoSpaceDN","bidi","adjustRightInd","snapToGrid","spacing","ind","contextualSpacing","mirrorIndents","suppressOverlap","jc","textDirection","textAlignment","textboxTightWrap","outlineLvl","divId","cnfStyle","rPr","sectPr"],
  rPr: ["rStyle","rFonts","b","bCs","i","iCs","caps","smallCaps","strike","dstrike","outline","shadow","emboss","imprint","noProof","snapToGrid","vanish","webHidden","color","spacing","w","kern","position","sz","szCs","highlight","u","effect","bdr","shd","fitText","vertAlign","rtl","cs","em","lang","eastAsianLayout","specVanish"],
  tcPr: ["cnfStyle","tcW","gridSpan","hMerge","vMerge","tcBorders","shd","noWrap","tcMar","textDirection","tcFitText","vAlign","hideMark"],
  trPr: ["cnfStyle","divId","gridBefore","gridAfter","wBefore","wAfter","cantSplit","trHeight","tblHeader","tblCellSpacing","jc","hidden"],
  tblPr: ["tblStyle","tblpPr","tblOverlap","bidiVisual","tblStyleRowBandSize","tblStyleColBandSize","tblW","jc","tblCellSpacing","tblInd","tblBorders","shd","tblLayout","tblCellMar","tblLook"],
  sectPr: ["headerReference","footerReference","footnotePr","endnotePr","type","pgSz","pgMar","paperSrc","pgBorders","lnNumType","pgNumType","cols","formProt","vAlign","noEndnote","titlePg","textDirection","bidi","rtlGutter","docGrid"],
};
const wrap = (tag, order, o) => "<w:" + tag + ">" + order.map((k) => o[k] || "").join("") + "</w:" + tag + ">";
const run = (t, r) => "<w:r>" + (r ? wrap("rPr", ORDER.rPr, r) : "") + '<w:t xml:space="preserve">' + esc(t) + "</w:t></w:r>";
const p = (runs, ppr) => "<w:p>" + (ppr ? wrap("pPr", ORDER.pPr, ppr) : "") + runs + "</w:p>";

const blocks = [];
blocks.push(p(run("服务器与 AI 算力资源申请", {
  rFonts: '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="黑体"/>', b: "<w:b/>",
  sz: '<w:sz w:val="36"/>', szCs: '<w:szCs w:val="36"/>',
}), { spacing: '<w:spacing w:before="0" w:after="100"/>', ind: '<w:ind w:firstLine="0"/>', jc: '<w:jc w:val="center"/>' }));

blocks.push(p(run("申请人：＿＿＿＿＿＿　　实业孵化社团　　2026 年 10 月 31 日", {
  color: '<w:color w:val="595959"/>', sz: '<w:sz w:val="18"/>',
}), { spacing: '<w:spacing w:before="0" w:after="180"/>', ind: '<w:ind w:firstLine="0"/>', jc: '<w:jc w:val="center"/>' }));

const cols = [620, 2000, 4800, 3600, 3550];
const rows = [
  ["序号", "申请事项", "申请原因", "大概规格", "对学校的回报"],
  ["1", "服务器", "需要申请服务器。", "", ""],
  ["2", "算力平台", "需要 AI 算力平台。", "", ""],
  ["3", "公网 IP", "需要公网 IP。", "", ""],
  ["4", "服务大厅智能客服", "服务大厅的智能客服能不能我来做，需要开放接口。", "", ""],
  ["5", "社团", "实业孵化社团，需要社团教室。", "", ""],
  ["6", "DeepSeek API", "需要 DeepSeek API。", "", ""],
];
const bd = (s) => '<w:' + s + ' w:val="single" w:sz="4" w:space="0" w:color="7F7F7F"/>';
const PPC = { spacing: '<w:spacing w:line="272" w:lineRule="auto"/>', ind: '<w:ind w:firstLine="0"/>' };
const PPC_C = { spacing: '<w:spacing w:line="272" w:lineRule="auto"/>', ind: '<w:ind w:firstLine="0"/>', jc: '<w:jc w:val="center"/>' };

let tbl = "<w:tbl>" + wrap("tblPr", ORDER.tblPr, {
  tblW: '<w:tblW w:w="14570" w:type="dxa"/>',
  jc: '<w:jc w:val="center"/>',
  tblBorders: "<w:tblBorders>" + ["top","left","bottom","right","insideH","insideV"].map(bd).join("") + "</w:tblBorders>",
  tblLayout: '<w:tblLayout w:type="fixed"/>',
  tblCellMar: '<w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar>',
  tblLook: '<w:tblLook w:val="04A0"/>',
}) + "<w:tblGrid>" + cols.map((c) => '<w:gridCol w:w="' + c + '"/>').join("") + "</w:tblGrid>";

rows.forEach((r, i) => {
  const hdr = i === 0;
  tbl += "<w:tr>" + wrap("trPr", ORDER.trPr, {
    cantSplit: "<w:cantSplit/>",
    trHeight: hdr ? "" : '<w:trHeight w:val="680" w:hRule="atLeast"/>',
    tblHeader: hdr ? "<w:tblHeader/>" : "",
  });
  r.forEach((c, j) => {
    const centered = hdr || j === 0 || j === 1;
    const rp = hdr
      ? { b: "<w:b/>", sz: '<w:sz w:val="20"/>', szCs: '<w:szCs w:val="20"/>' }
      : { sz: '<w:sz w:val="20"/>', szCs: '<w:szCs w:val="20"/>' };
    tbl += "<w:tc>" + wrap("tcPr", ORDER.tcPr, {
      tcW: '<w:tcW w:w="' + cols[j] + '" w:type="dxa"/>',
      shd: hdr ? '<w:shd w:val="clear" w:color="auto" w:fill="ECECEC"/>' : "",
      vAlign: '<w:vAlign w:val="center"/>',
    }) + p(run(c, rp), centered ? PPC_C : PPC) + "</w:tc>";
  });
  tbl += "</w:tr>";
});
tbl += "</w:tbl>";
blocks.push(tbl);

blocks.push(p(run("备注：申请原因按本人陈述填写；“大概规格”与“对学校的回报”待与信息中心确认后补充。",
  { color: '<w:color w:val="404040"/>', sz: '<w:sz w:val="18"/>' }),
  { spacing: '<w:spacing w:before="160" w:after="0"/>', ind: '<w:ind w:firstLine="0"/>' }));

const sectPr = wrap("sectPr", ORDER.sectPr, {
  footerReference: '<w:footerReference w:type="default" r:id="rId2"/>',
  pgSz: '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>',
  pgMar: '<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/>',
  cols: '<w:cols w:space="425"/>',
  docGrid: '<w:docGrid w:type="lines" w:linePitch="312"/>',
});

const documentXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>' +
  blocks.join("") + sectPr + "</w:body></w:document>";

const stylesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  "<w:docDefaults><w:rPrDefault><w:rPr>" +
  '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"/>' +
  '<w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="en-US" w:eastAsia="zh-CN"/>' +
  "</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>" +
  '<w:spacing w:line="360" w:lineRule="auto"/><w:ind w:firstLineChars="0" w:firstLine="0"/><w:jc w:val="both"/>' +
  "</w:pPr></w:pPrDefault></w:docDefaults>" +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/>' +
  '<w:pPr><w:spacing w:line="360" w:lineRule="auto" w:before="0" w:after="0"/><w:jc w:val="both"/></w:pPr>' +
  '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr></w:style>' +
  "</w:styles>";

const GRAY = { color: '<w:color w:val="808080"/>', sz: '<w:sz w:val="16"/>' };
const fld = (type) => '<w:r>' + wrap("rPr", ORDER.rPr, GRAY) +
  (type === "instr" ? '<w:instrText xml:space="preserve"> PAGE </w:instrText>' : '<w:fldChar w:fldCharType="' + type + '"/>') + "</w:r>";
const footerXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
  "<w:p>" + wrap("pPr", ORDER.pPr, { ind: '<w:ind w:firstLine="0"/>', jc: '<w:jc w:val="center"/>' }) +
  run("第 ", GRAY) + fld("begin") + fld("instr") + fld("separate") + run("1", GRAY) + fld("end") + run(" 页", GRAY) +
  "</w:p></w:ftr>";

const settingsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:zoom w:percent="100"/><w:defaultTabStop w:val="420"/>' +
  '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>' +
  "</w:settings>";

const contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
  '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
  '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' +
  '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' +
  '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
  '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
  "</Types>";

const rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
  '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
  '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
  "</Relationships>";

const docRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
  '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>' +
  '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>' +
  "</Relationships>";

const coreXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
  'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
  'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
  "<dc:title>服务器与 AI 算力资源申请（规格表）</dc:title><dc:creator>实业孵化社团</dc:creator>" +
  "<cp:revision>1</cp:revision>" +
  '<dcterms:created xsi:type="dcterms:W3CDTF">2026-10-31T04:00:00Z</dcterms:created>' +
  '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-10-31T04:00:00Z</dcterms:modified>' +
  "</cp:coreProperties>";

const appXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' +
  "<Application>Microsoft Office Word</Application><Pages>1</Pages></Properties>";

fs.writeFileSync(OUT, zip([
  { name: "[Content_Types].xml", data: contentTypes },
  { name: "_rels/.rels", data: rootRels },
  { name: "word/document.xml", data: documentXml },
  { name: "word/_rels/document.xml.rels", data: docRels },
  { name: "word/styles.xml", data: stylesXml },
  { name: "word/settings.xml", data: settingsXml },
  { name: "word/footer1.xml", data: footerXml },
  { name: "docProps/core.xml", data: coreXml },
  { name: "docProps/app.xml", data: appXml },
]));
console.log("blocks", blocks.length, "written");
