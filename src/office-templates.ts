// Minimal, empty Office Open XML packages assembled with stored ZIP entries.
export function officeTemplate(kind: "word" | "presentation"): Uint8Array {
  const main = kind === "word" ? "word/document.xml" : "ppt/presentation.xml";
  const type = kind === "word" ? "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml" : "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml";
  const p = "http://schemas.openxmlformats.org/presentationml/2006/main";
  const a = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const rels = "http://schemas.openxmlformats.org/package/2006/relationships";
  const overrides = kind === "presentation" ? `<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>` : "";
  const files: Record<string, string> = {
    "[Content_Types].xml": `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/${main}" ContentType="${type}"/>${overrides}</Types>`,
    "_rels/.rels": `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="${main}"/></Relationships>`,
    [main]: kind === "word" ? `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/><w:sectPr/></w:body></w:document>` : `<?xml version="1.0" encoding="UTF-8"?><p:presentation xmlns:p="${p}" xmlns:r="${r}"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldSz cx="9144000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle/></p:presentation>`,
  };
  if (kind === "presentation") {
    const tree = `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm/></p:grpSpPr></p:spTree>`;
    const colorMap = `bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"`;
    const colors = [["dk1", "000000"], ["lt1", "FFFFFF"], ["dk2", "1F2937"], ["lt2", "F3F4F6"], ["accent1", "2563EB"], ["accent2", "DC2626"], ["accent3", "16A34A"], ["accent4", "9333EA"], ["accent5", "EA580C"], ["accent6", "0891B2"], ["hlink", "0000FF"], ["folHlink", "800080"]].map(([name, value]) => `<a:${name}><a:srgbClr val="${value}"/></a:${name}>`).join("");
    const font = `<a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/>`;
    const solid = `<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>`;
    const line = `<a:ln w="12700" cap="flat" cmpd="sng" algn="ctr">${solid}<a:prstDash val="solid"/><a:round/></a:ln>`;
    files["ppt/_rels/presentation.xml.rels"] = `<Relationships xmlns="${rels}"><Relationship Id="rId1" Type="${r}/slideMaster" Target="slideMasters/slideMaster1.xml"/><Relationship Id="rId2" Type="${r}/presProps" Target="presProps.xml"/></Relationships>`;
    files["ppt/presProps.xml"] = `<p:presentationPr xmlns:p="${p}"/>`;
    files["ppt/slideMasters/slideMaster1.xml"] = `<p:sldMaster xmlns:p="${p}" xmlns:a="${a}" xmlns:r="${r}"><p:cSld>${tree}</p:cSld><p:clrMap ${colorMap}/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>`;
    files["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = `<Relationships xmlns="${rels}"><Relationship Id="rId1" Type="${r}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="${r}/theme" Target="../theme/theme1.xml"/></Relationships>`;
    files["ppt/slideLayouts/slideLayout1.xml"] = `<p:sldLayout xmlns:p="${p}" xmlns:a="${a}" type="blank" preserve="1"><p:cSld name="Blank">${tree}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
    files["ppt/slideLayouts/_rels/slideLayout1.xml.rels"] = `<Relationships xmlns="${rels}"><Relationship Id="rId1" Type="${r}/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`;
    files["ppt/theme/theme1.xml"] = `<a:theme xmlns:a="${a}" name="Default"><a:themeElements><a:clrScheme name="Default">${colors}</a:clrScheme><a:fontScheme name="Default"><a:majorFont>${font}</a:majorFont><a:minorFont>${font}</a:minorFont></a:fontScheme><a:fmtScheme name="Default"><a:fillStyleLst>${solid.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${line.repeat(3)}</a:lnStyleLst><a:effectStyleLst>${"<a:effectStyle><a:effectLst/></a:effectStyle>".repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${solid.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
  }
  const encoder = new TextEncoder(), local: Uint8Array[] = [], central: Uint8Array[] = [];
  let offset = 0;
  for (const [name, text] of Object.entries(files)) {
    const filename = encoder.encode(name), data = encoder.encode(text);
    let crc = 0xffffffff;
    for (const byte of data) { crc ^= byte; for (let i = 0; i < 8; i++) crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1)); }
    crc = (crc ^ 0xffffffff) >>> 0;
    const entry = new Uint8Array(30 + filename.length + data.length), v = new DataView(entry.buffer);
    v.setUint32(0, 0x04034b50, true); v.setUint16(4, 20, true); v.setUint32(14, crc, true); v.setUint32(18, data.length, true); v.setUint32(22, data.length, true); v.setUint16(26, filename.length, true);
    entry.set(filename, 30); entry.set(data, 30 + filename.length); local.push(entry);
    const record = new Uint8Array(46 + filename.length), c = new DataView(record.buffer);
    c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint32(16, crc, true); c.setUint32(20, data.length, true); c.setUint32(24, data.length, true); c.setUint16(28, filename.length, true); c.setUint32(42, offset, true); record.set(filename, 46); central.push(record); offset += entry.length;
  }
  const centralSize = central.reduce((n, c) => n + c.length, 0), end = new Uint8Array(22), e = new DataView(end.buffer);
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, central.length, true); e.setUint16(10, central.length, true); e.setUint32(12, centralSize, true); e.setUint32(16, offset, true);
  const result = new Uint8Array(offset + centralSize + end.length); let cursor = 0;
  for (const part of [...local, ...central, end]) { result.set(part, cursor); cursor += part.length; }
  return result;
}
