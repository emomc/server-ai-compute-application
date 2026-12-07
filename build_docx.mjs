
import fs from "node:fs";
import zlib from "node:zlib";

const OUT = "D:\\Users\\Administrator\\Desktop\\网络\\服务器与AI算力资源申请.docx";

/* ---------------- zip ---------------- */
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();
const crc32 = (b) => {
  let c = 0xffffffff;
  for (let i = 0; i < b.length; i++) c = CRC_TABLE[(c ^ b[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
};
function zip(files) {
  const locals = [], centrals = [];
  let offset = 0;
  const time = (12 << 11) | (0 << 5);
  const date = ((2026 - 1980) << 9) | (10 << 5) | 31;
  for (const f of files) {
    const nb = Buffer.from(f.name, "utf8");
    const data = Buffer.from(f.data, "utf8");
    const comp = zlib.deflateRawSync(data, { level: 9 });
    const crc = crc32(data);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0); lh.writeUInt16LE(20, 4); lh.writeUInt16LE(0x0800, 6);
    lh.writeUInt16LE(8, 8); lh.writeUInt16LE(time, 10); lh.writeUInt16LE(date, 12);
    lh.writeUInt32LE(crc, 14); lh.writeUInt32LE(comp.length, 18); lh.writeUInt32LE(data.length, 22);
    lh.writeUInt16LE(nb.length, 26); lh.writeUInt16LE(0, 28);
    locals.push(lh, nb, comp);
    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0); ch.writeUInt16LE(20, 4); ch.writeUInt16LE(20, 6);
    ch.writeUInt16LE(0x0800, 8); ch.writeUInt16LE(8, 10); ch.writeUInt16LE(time, 12);
    ch.writeUInt16LE(date, 14); ch.writeUInt32LE(crc, 16); ch.writeUInt32LE(comp.length, 20);
    ch.writeUInt32LE(data.length, 24); ch.writeUInt16LE(nb.length, 28);
    ch.writeUInt16LE(0, 30); ch.writeUInt16LE(0, 32); ch.writeUInt16LE(0, 34);
    ch.writeUInt16LE(0, 36); ch.writeUInt32LE(0, 38); ch.writeUInt32LE(offset, 42);
    centrals.push(ch, nb);
    offset += lh.length + nb.length + comp.length;
  }
  const cd = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0); eocd.writeUInt16LE(0, 4); eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(files.length, 8); eocd.writeUInt16LE(files.length, 10);
  eocd.writeUInt32LE(cd.length, 12); eocd.writeUInt32LE(offset, 16); eocd.writeUInt16LE(0, 20);
  return Buffer.concat([...locals, cd, eocd]);
}

/* ------- schema-ordered element emitters ------- */
const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const ORDER = {
  pPr: ["pStyle","keepNext","keepLines","pageBreakBefore","widowControl","numPr","pBdr","shd","tabs",
        "suppressAutoHyphens","kinsoku","wordWrap","overflowPunct","topLinePunct","autoSpaceDE","autoSpaceDN",
        "bidi","adjustRightInd","snapToGrid","spacing","ind","contextualSpacing","mirrorIndents","suppressOverlap",
        "jc","textDirection","textAlignment","textboxTightWrap","outlineLvl","divId","cnfStyle","rPr","sectPr"],
  rPr: ["rStyle","rFonts","b","bCs","i","iCs","caps","smallCaps","strike","dstrike","outline","shadow","emboss",
        "imprint","noProof","snapToGrid","vanish","webHidden","color","spacing","w","kern","position","sz","szCs",
        "highlight","u","effect","bdr","shd","fitText","vertAlign","rtl","cs","em","lang","eastAsianLayout","specVanish"],
  tcPr: ["cnfStyle","tcW","gridSpan","hMerge","vMerge","tcBorders","shd","noWrap","tcMar","textDirection","tcFitText","vAlign","hideMark"],
  trPr: ["cnfStyle","divId","gridBefore","gridAfter","wBefore","wAfter","cantSplit","trHeight","tblHeader","tblCellSpacing","jc","hidden"],
  tblPr: ["tblStyle","tblpPr","tblOverlap","bidiVisual","tblStyleRowBandSize","tblStyleColBandSize","tblW","jc","tblCellSpacing","tblInd","tblBorders","shd","tblLayout","tblCellMar","tblLook"],
  sectPr: ["headerReference","footerReference","footnotePr","endnotePr","type","pgSz","pgMar","paperSrc","pgBorders","lnNumType","pgNumType","cols","formProt","vAlign","noEndnote","titlePg","textDirection","bidi","rtlGutter","docGrid"],
};
const wrap = (tag, order, o) => "<w:" + tag + ">" + order.map((k) => o[k] || "").join("") + "</w:" + tag + ">";

const run = (t, r) => "<w:r>" + (r ? wrap("rPr", ORDER.rPr, r) : "") + '<w:t xml:space="preserve">' + esc(t) + "</w:t></w:r>";
const p = (runs, ppr) => "<w:p>" + (ppr ? wrap("pPr", ORDER.pPr, ppr) : "") + runs + "</w:p>";

/* ---------------- content ---------------- */
const blocks = [];
const PPR = {
  title:    { spacing: '<w:spacing w:before="0" w:after="200"/>', ind: '<w:ind w:firstLine="0"/>', jc: '<w:jc w:val="center"/>' },
  subtitle: { spacing: '<w:spacing w:before="0" w:after="160"/>', ind: '<w:ind w:firstLine="0"/>', jc: '<w:jc w:val="center"/>' },
  meta:     { spacing: '<w:spacing w:before="0" w:after="320"/>', ind: '<w:ind w:firstLine="0"/>', jc: '<w:jc w:val="center"/>' },
  h1:       { pStyle: '<w:pStyle w:val="Heading1"/>', keepNext: "<w:keepNext/>", ind: '<w:ind w:firstLine="0"/>' },
  h2:       { pStyle: '<w:pStyle w:val="Heading2"/>', keepNext: "<w:keepNext/>", ind: '<w:ind w:firstLine="0"/>' },
  body:     { ind: '<w:ind w:firstLineChars="200" w:firstLine="420"/>' },
  list:     { ind: '<w:ind w:leftChars="400" w:left="840" w:hangingChars="200" w:hanging="420"/>' },
  cell:     { spacing: '<w:spacing w:line="288" w:lineRule="auto"/>', ind: '<w:ind w:firstLine="0"/>' },
  cellc:    { spacing: '<w:spacing w:line="288" w:lineRule="auto"/>', ind: '<w:ind w:firstLine="0"/>', jc: '<w:jc w:val="center"/>' },
};
const H1 = (t) => blocks.push(p(run(t), PPR.h1));
const H2 = (t) => blocks.push(p(run(t), PPR.h2));
const BP = (t) => blocks.push(p(run(t), PPR.body));
const LI = (t) => blocks.push(p(run(t), PPR.list));

blocks.push(p(run("服务器与 AI 算力资源申请",
  { rFonts: '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="黑体"/>', b: "<w:b/>", sz: '<w:sz w:val="44"/>', szCs: '<w:szCs w:val="44"/>' }), PPR.title));
blocks.push(p(run("——兼述服务大厅智能客服项目接口需求及社团场地申请",
  { rFonts: '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="楷体"/>', color: '<w:color w:val="404040"/>', sz: '<w:sz w:val="24"/>' }), PPR.subtitle));
blocks.push(p(run("申请人：＿＿＿＿＿＿　　所属：实业孵化社团　　日期：2026 年 10 月 31 日",
  { color: '<w:color w:val="595959"/>', sz: '<w:sz w:val="21"/>' }), PPR.meta));

H1("一、事项概述");
BP("因开展人工智能应用开发与部署，现需申请服务器（AI 算力平台）资源、DeepSeek API 调用权限及公网 IP 地址；同时拟承接服务大厅智能客服系统的建设与运维，需相关业务系统开放接口；此外，实业孵化社团需申请社团教室作为活动与研发场地。现将各项需求汇总说明如下。");

H1("二、资源申请事项");
H2("（一）服务器（AI 算力平台）");
BP("用途：模型部署、智能客服服务端运行、开发调试与演示环境。");
BP("配置需求：CPU／GPU、内存、存储、带宽等具体规格待与技术部门确认。");
BP("使用期限：＿＿＿＿＿＿。");
H2("（二）DeepSeek API 接口");
BP("用途：为智能客服提供多轮问答、文本理解与知识库检索能力。");
BP("申请内容：API 密钥及调用额度；预估日均调用 ＿＿ 次，峰值 ＿＿ 次。");
H2("（三）公网 IP 地址");
BP("用途：使智能客服服务可被服务大厅终端及外部用户访问。");
BP("数量：1 个，建议采用固定公网 IP。");
BP("配套需求：开放相应端口，或配置反向代理与域名解析。");

/* table */
const cols = [700, 2500, 3100, 2726];
const rows = [
  ["序号", "申请事项", "主要用途", "说明"],
  ["1", "服务器（AI 算力平台）", "模型部署与服务运行", "配置与期限待确认"],
  ["2", "DeepSeek API 接口", "智能客服问答与知识库检索", "需 API Key 及调用额度"],
  ["3", "公网 IP 地址", "对外提供服务访问", "建议固定 IP，需开放端口"],
];
const bd = (s) => '<w:' + s + ' w:val="single" w:sz="4" w:space="0" w:color="7F7F7F"/>';
let tbl = "<w:tbl>" + wrap("tblPr", ORDER.tblPr, {
  tblW: '<w:tblW w:w="9026" w:type="dxa"/>',
  jc: '<w:jc w:val="center"/>',
  tblBorders: "<w:tblBorders>" + ["top","left","bottom","right","insideH","insideV"].map(bd).join("") + "</w:tblBorders>",
  tblLayout: '<w:tblLayout w:type="fixed"/>',
  tblCellMar: '<w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar>',
}) + "<w:tblGrid>" + cols.map((c) => '<w:gridCol w:w="' + c + '"/>').join("") + "</w:tblGrid>";
rows.forEach((r, i) => {
  const hdr = i === 0;
  tbl += "<w:tr>" + wrap("trPr", ORDER.trPr, { cantSplit: "<w:cantSplit/>", tblHeader: hdr ? "<w:tblHeader/>" : "" });
  r.forEach((c, j) => {
    tbl += "<w:tc>" + wrap("tcPr", ORDER.tcPr, {
      tcW: '<w:tcW w:w="' + cols[j] + '" w:type="dxa"/>',
      shd: hdr ? '<w:shd w:val="clear" w:color="auto" w:fill="ECECEC"/>' : "",
      vAlign: '<w:vAlign w:val="center"/>',
    });
    tbl += p(run(c, hdr ? { b: "<w:b/>" } : null), hdr ? PPR.cellc : PPR.cell);
    tbl += "</w:tc>";
  });
  tbl += "</w:tr>";
});
tbl += "</w:tbl>";
blocks.push(tbl);

H1("三、服务大厅智能客服项目");
H2("（一）承接意向");
BP("关于服务大厅的智能客服，本人（本团队）希望承接其开发与运维工作。系统拟基于 DeepSeek API 构建对话与知识库问答能力，后端服务部署于本次申请的服务器，并通过公网 IP 对外提供服务。");
H2("（二）需开放的接口");
LI("1. 业务查询接口：查询办事指南、办理进度、窗口与排队叫号等信息。");
LI("2. 身份认证接口：识别来访师生或办事人身份，实现个性化答复与权限控制。");
LI("3. 知识库接口：同步政策文件、办事流程等资料，支撑检索增强问答。");
LI("4. 工单与转人工接口：超出智能客服处理范围时，转接人工坐席并生成工单。");
LI("5. 数据统计接口：统计咨询量、高频问题、满意度等运行指标。");
H2("（三）待确认事项");
BP("接口开放范围与审批流程、数据安全与个人信息保护要求、系统对接方式（直连 API 或统一网关）、上线时间与验收标准。");

H1("四、实业孵化社团");
H2("（一）社团教室申请");
BP("用途：社团例会、项目研讨、创业辅导与培训活动。");
BP("需求：固定使用时段 ＿＿＿＿＿＿，容纳人数 ＿＿ 人，需配备投影与网络。");
H2("（二）与项目的结合");
BP("社团教室可作为智能客服项目的研讨、演示与培训场地，便于社团成员参与开发、测试与日常维护。");

H1("五、后续需补充的信息");
LI("1. 服务器配置规格与预算；");
LI("2. DeepSeek API 调用额度与计费方式；");
LI("3. 公网 IP 及端口开放的审批流程；");
LI("4. 服务大厅各业务接口的对接负责人；");
LI("5. 社团教室的使用时段与审批结果。");

const sectPr = wrap("sectPr", ORDER.sectPr, {
  footerReference: '<w:footerReference w:type="default" r:id="rId2"/>',
  pgSz: '<w:pgSz w:w="11906" w:h="16838"/>',
  pgMar: '<w:pgMar w:top="1440" w:right="1418" w:bottom="1440" w:left="1418" w:header="851" w:footer="992" w:gutter="0"/>',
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
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>' +
  '<w:pPr><w:keepNext/><w:spacing w:before="360" w:after="160" w:line="340" w:lineRule="auto"/><w:ind w:firstLineChars="0" w:firstLine="0"/><w:jc w:val="left"/><w:outlineLvl w:val="0"/></w:pPr>' +
  '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="黑体"/><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>' +
  '<w:pPr><w:keepNext/><w:spacing w:before="260" w:after="120" w:line="340" w:lineRule="auto"/><w:ind w:firstLineChars="0" w:firstLine="0"/><w:jc w:val="left"/><w:outlineLvl w:val="1"/></w:pPr>' +
  '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="黑体"/><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>' +
  "</w:styles>";

const GRAY = { color: '<w:color w:val="808080"/>', sz: '<w:sz w:val="18"/>' };
const fld = (type, inner) => '<w:r>' + wrap("rPr", ORDER.rPr, GRAY) +
  (type === "instr" ? '<w:instrText xml:space="preserve"> PAGE </w:instrText>' : '<w:fldChar w:fldCharType="' + type + '"/>') + "</w:r>";
const footerXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
  "<w:p>" + wrap("pPr", ORDER.pPr, { ind: '<w:ind w:firstLine="0"/>', jc: '<w:jc w:val="center"/>' }) +
  run("第 ", GRAY) + fld("begin") + fld("instr") + fld("separate") + run("1", GRAY) + fld("end") +
  run(" 页", GRAY) + "</w:p></w:ftr>";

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
  "<dc:title>服务器与 AI 算力资源申请</dc:title><dc:creator>实业孵化社团</dc:creator>" +
  "<cp:lastModifiedBy>实业孵化社团</cp:lastModifiedBy><cp:revision>1</cp:revision>" +
  '<dcterms:created xsi:type="dcterms:W3CDTF">2026-10-31T04:00:00Z</dcterms:created>' +
  '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-10-31T04:00:00Z</dcterms:modified>' +
  "</cp:coreProperties>";

const appXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' +
  "<Application>Microsoft Office Word</Application><Pages>2</Pages></Properties>";

const out = zip([
  { name: "[Content_Types].xml", data: contentTypes },
  { name: "_rels/.rels", data: rootRels },
  { name: "word/document.xml", data: documentXml },
  { name: "word/_rels/document.xml.rels", data: docRels },
  { name: "word/styles.xml", data: stylesXml },
  { name: "word/settings.xml", data: settingsXml },
  { name: "word/footer1.xml", data: footerXml },
  { name: "docProps/core.xml", data: coreXml },
  { name: "docProps/app.xml", data: appXml },
]);
fs.writeFileSync(OUT, out);
console.log("written", out.length, "bytes,", blocks.length, "blocks");
