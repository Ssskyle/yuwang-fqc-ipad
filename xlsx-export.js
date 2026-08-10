(function (root) {
  "use strict";

  const MOBILE_HEADERS = [
    "记录序号", "终检记录ID", "记录状态", "日期", "班别", "发现环节", "系列", "产品名称", "料号", "检验数量",
    "不良数量", "不良比例", "不良原因", "操作员", "机台编号", "责任部门", "处理情况", "终检员", "照片定位", "备注"
  ];
  const PHOTO_HEADERS = ["照片ID", "终检记录ID", "序号", "照片类型", "锚点", "添加时间", "SHA256"];

  function xml(value) {
    return String(value == null ? "" : value).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&apos;");
  }

  function colName(index) {
    let value = index + 1;
    let output = "";
    while (value > 0) {
      const rest = (value - 1) % 26;
      output = String.fromCharCode(65 + rest) + output;
      value = Math.floor((value - 1) / 26);
    }
    return output;
  }

  function dateSerial(value) {
    const parts = String(value).split("-").map(Number);
    return Math.floor((Date.UTC(parts[0], parts[1] - 1, parts[2]) - Date.UTC(1899, 11, 30)) / 86400000);
  }

  function textCell(address, value, style) {
    return `<c r="${address}" t="inlineStr"${style == null ? "" : ` s="${style}"`}><is><t xml:space="preserve">${xml(value)}</t></is></c>`;
  }

  function numberCell(address, value, style) {
    const numeric = Number(value);
    return `<c r="${address}"${style == null ? "" : ` s="${style}"`}><v>${Number.isFinite(numeric) ? numeric : 0}</v></c>`;
  }

  function makeRow(rowNumber, values, options) {
    const opts = options || {};
    return `<row r="${rowNumber}"${opts.height ? ` ht="${opts.height}" customHeight="1"` : ""}>${values.map((value, index) => {
      const address = `${colName(index)}${rowNumber}`;
      if (value && value.__kind === "number") return numberCell(address, value.value, value.style);
      if (value && value.__kind === "date") return numberCell(address, dateSerial(value.value), 1);
      return textCell(address, value == null ? "" : value, opts.header ? 3 : opts.style);
    }).join("")}</row>`;
  }

  function worksheet(rows, widths, options) {
    const opts = options || {};
    const columns = widths.map((width, index) => `<col min="${index + 1}" max="${index + 1}" width="${width}" customWidth="1"/>`).join("");
    const rowXml = rows.map((row, index) => makeRow(index + 1, row.values || row, row.options || {})).join("");
    const maxColumn = colName(Math.max(0, widths.length - 1));
    const relationships = opts.drawing ? `<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>` : "";
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:${maxColumn}${Math.max(1, rows.length)}"/>
  <sheetViews><sheetView workbookViewId="0">${opts.freeze ? `<pane ySplit="${opts.freeze}" topLeftCell="A${opts.freeze + 1}" activePane="bottomLeft" state="frozen"/>` : ""}</sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="18"/>
  <cols>${columns}</cols><sheetData>${rowXml}</sheetData>
  ${opts.autoFilter ? `<autoFilter ref="${opts.autoFilter}"/>` : ""}${relationships}
</worksheet>`;
  }

  function tableXml(id, name, displayName, ref, headers) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="${id}" name="${name}" displayName="${displayName}" ref="${ref}" totalsRowShown="0">
  <autoFilter ref="${ref}"/><tableColumns count="${headers.length}">${headers.map((header, index) => `<tableColumn id="${index + 1}" name="${xml(header)}"/>`).join("")}</tableColumns>
  <tableStyleInfo name="TableStyleMedium4" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>`;
  }

  function stylesXml() {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/><numFmt numFmtId="165" formatCode="0.00%"/></numFmts>
  <fonts count="3"><font><sz val="10"/><name val="Aptos"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Aptos"/></font><font><b/><sz val="12"/><name val="Aptos"/></font></fonts>
  <fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF102B5C"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF0EF"/><bgColor indexed="64"/></patternFill></fill></fills>
  <borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFD8DEDB"/></left><right style="thin"><color rgb="FFD8DEDB"/></right><top style="thin"><color rgb="FFD8DEDB"/></top><bottom style="thin"><color rgb="FFD8DEDB"/></bottom><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="6">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;
  }

  function drawingXml(entries) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
${entries.map((entry, index) => `<xdr:oneCellAnchor>
  <xdr:from><xdr:col>${entry.col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${entry.row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
  <xdr:ext cx="2286000" cy="1524000"/>
  <xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${index + 1}" name="FQC_${xml(entry.photo.id)}"/><xdr:cNvPicPr/></xdr:nvPicPr>
  <xdr:blipFill><a:blip r:embed="rId${index + 1}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
  <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2286000" cy="1524000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/>
</xdr:oneCellAnchor>`).join("\n")}
</xdr:wsDr>`;
  }

  function contentTypes(sheetCount, tableCount, hasDrawing) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpeg" ContentType="image/jpeg"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${Array.from({length: sheetCount}, (_, index) => `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}
  ${Array.from({length: tableCount}, (_, index) => `<Override PartName="/xl/tables/table${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`).join("")}
  ${hasDrawing ? '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' : ""}
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`;
  }

  async function build(input) {
    if (!root.JSZip) throw new Error("Excel 组件未加载");
    const zip = new root.JSZip();
    const records = input.records.slice().sort((a, b) => a.sequence - b.sequence);
    const photoEntries = [];
    const photoRows = [PHOTO_HEADERS];

    records.forEach((record, recordIndex) => {
      const recordPhotos = (input.photosByRecord[record.id] || []).slice().sort((a, b) => a.sequence - b.sequence);
      const baseRow = 2 + recordIndex * 23;
      recordPhotos.forEach((photo, photoIndex) => {
        const col = [0, 4, 8][photoIndex % 3];
        const row = baseRow + Math.floor(photoIndex / 3) * 11;
        const anchor = `${colName(col)}${row + 1}`;
        photoEntries.push({ photo, col, row, anchor, recordId: record.id });
        photoRows.push([photo.id, record.id, photoIndex + 1, photo.type || "现场照片", anchor, photo.addedAt || "", photo.sha256 || ""]);
      });
    });

    const summaryHeaders = ["终检记录ID", "状态", "日期", "班别", "发现环节", "产品名称", "料号", "检验数量", "不良数量", "不良比例", "不良原因", "责任部门", "处理情况", "照片数", "备注"];
    const summaryRows = [summaryHeaders].concat(records.map(record => [
      record.id, record.status === "void" ? "作废" : "有效", input.batch.date, input.batch.shift, record.stage, record.productName, record.partNo,
      {__kind:"number", value:record.inspectionQty}, {__kind:"number", value:record.defectQty}, {__kind:"number", value:record.inspectionQty ? record.defectQty / record.inspectionQty : 0, style:2},
      record.defectReason || "", record.department || "", record.handling || "", (input.photosByRecord[record.id] || []).length, record.notes || ""
    ]));

    const systemRows = [MOBILE_HEADERS].concat(records.map(record => {
      const photoLocator = `P${String(record.sequence).padStart(3, "0")}`;
      return [
        record.sequence, record.id, record.status === "void" ? "作废" : "有效", {__kind:"date", value:input.batch.date}, input.batch.shift, record.stage, record.series,
        record.productName, record.partNo, {__kind:"number", value:record.inspectionQty}, {__kind:"number", value:record.defectQty},
        {__kind:"number", value:record.inspectionQty ? record.defectQty / record.inspectionQty : 0, style:2}, record.defectReason || "", record.operator || "", record.machine || "",
        record.department || "", record.handling || "", input.batch.inspector, photoLocator, record.notes || ""
      ];
    }));

    const abnormalRows = [["异常摘要"]];
    records.filter(record => record.status !== "void" && record.defectQty > 0).forEach(record => {
      const rate = record.inspectionQty ? (record.defectQty / record.inspectionQty * 100).toFixed(2) : "0.00";
      abnormalRows.push([`【终检异常】${input.batch.date} ${input.batch.shift} | ${record.productName} | ${record.partNo} | 检验${record.inspectionQty} / 不良${record.defectQty}（${rate}%） | ${record.defectReason} | 责任：${record.department} | 处理：${record.handling} | 记录ID：${record.id}`]);
    });
    if (abnormalRows.length === 1) abnormalRows.push(["本批无异常记录"]);

    const evidenceRows = [];
    records.forEach((record, index) => {
      const base = index * 23;
      evidenceRows[base] = { values: [`${record.productName} | ${record.partNo} | ${record.id}`], options: { style: 4, height: 24 } };
      for (let row = 1; row < 23; row += 1) evidenceRows[base + row] = { values: [""], options: { height: row === 1 || row === 12 ? 20 : 18 } };
    });
    if (!evidenceRows.length) evidenceRows.push(["本批无照片"]);

    const auditRows = [["操作ID", "终检记录ID", "批次ID", "动作", "时间", "原因"]].concat((input.audits || []).map(item => [item.id, item.recordId || "", item.batchId || "", item.action, item.at, item.reason || ""]));
    const masterRows = [
      ["字段", "值"], ["主数据版本", input.master.version], ["生成时间", input.master.generatedAt || ""], ["产品数量", input.master.payload.products.length],
      ["主数据SHA256", input.master.integrity && input.master.integrity.sha256 || ""], ["批次ID", input.batch.id], ["导出时间", new Date().toISOString()]
    ];

    const sheets = [
      {name:"记录清单", xml:worksheet(summaryRows.map((r,i)=>({values:r,options:i===0?{header:true,height:24}:{style:5}})), [32,10,13,10,13,34,25,12,12,12,24,14,32,10,28], {freeze:1,autoFilter:`A1:O${summaryRows.length}`})},
      {name:"系统数据", hidden:true, xml:worksheet(systemRows.map((r,i)=>({values:r,options:i===0?{header:true,height:24}:{style:5}})), [10,32,10,13,10,13,18,34,25,12,12,12,24,15,15,14,32,14,12,28], {freeze:1}), table:1},
      {name:"异常通知", xml:worksheet(abnormalRows.map((r,i)=>({values:r,options:i===0?{header:true,height:24}:{style:5,height:42}})), [150], {freeze:1})},
      {name:"照片证据", xml:worksheet(evidenceRows, [32,12,12,12,32,12,12,12,32,12,12], {drawing:photoEntries.length>0}), drawing:photoEntries.length>0},
      {name:"照片索引", xml:worksheet(photoRows.map((r,i)=>({values:r,options:i===0?{header:true,height:24}:{style:5}})), [30,32,8,14,12,24,68], {freeze:1}), table:2},
      {name:"操作日志", xml:worksheet(auditRows.map((r,i)=>({values:r,options:i===0?{header:true,height:24}:{style:5}})), [30,32,28,14,24,40], {freeze:1,autoFilter:`A1:F${auditRows.length}`})},
      {name:"主数据版本", xml:worksheet(masterRows.map((r,i)=>({values:r,options:i===0?{header:true,height:24}:{style:5}})), [24,90], {freeze:1})}
    ];

    zip.file("[Content_Types].xml", contentTypes(sheets.length, 2, photoEntries.length > 0));
    zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`);
    zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets>${sheets.map((sheet,index)=>`<sheet name="${xml(sheet.name)}" sheetId="${index+1}" r:id="rId${index+1}"${sheet.hidden?' state="hidden"':""}/>`).join("")}</sheets><calcPr calcId="191029" fullCalcOnLoad="0"/></workbook>`);
    zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_,index)=>`<Relationship Id="rId${index+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${index+1}.xml"/>`).join("")}<Relationship Id="rId${sheets.length+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
    zip.file("xl/styles.xml", stylesXml());

    sheets.forEach((sheet, index) => {
      zip.file(`xl/worksheets/sheet${index + 1}.xml`, sheet.xml);
      if (sheet.table) {
        zip.file(`xl/worksheets/_rels/sheet${index + 1}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table${sheet.table}.xml"/></Relationships>`);
        const original = sheet.xml;
        sheet.xml = original.replace("</worksheet>", `<tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>`);
        zip.file(`xl/worksheets/sheet${index + 1}.xml`, sheet.xml);
      }
      if (sheet.drawing) zip.file(`xl/worksheets/_rels/sheet${index + 1}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>`);
    });

    zip.file("xl/tables/table1.xml", tableXml(1, "MobileEntryTable", "MobileEntryTable", `A1:T${systemRows.length}`, MOBILE_HEADERS));
    const photoTableRows = Math.max(2, photoRows.length);
    if (photoRows.length === 1) {
      zip.file("xl/worksheets/sheet5.xml", worksheet([{values:PHOTO_HEADERS,options:{header:true,height:24}},{values:["","","","","","",""]}], [30,32,8,14,12,24,68], {freeze:1}).replace("</worksheet>", '<tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>'));
    }
    zip.file("xl/tables/table2.xml", tableXml(2, "PhotoManifestTable", "PhotoManifestTable", `A1:G${photoTableRows}`, PHOTO_HEADERS));

    if (photoEntries.length) {
      zip.file("xl/drawings/drawing1.xml", drawingXml(photoEntries));
      zip.file("xl/drawings/_rels/drawing1.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${photoEntries.map((_,index)=>`<Relationship Id="rId${index+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image${index+1}.jpeg"/>`).join("")}</Relationships>`);
      for (let index = 0; index < photoEntries.length; index += 1) {
        const bytes = await photoEntries[index].photo.blob.arrayBuffer();
        zip.file(`xl/media/image${index + 1}.jpeg`, bytes);
      }
    }

    zip.file("docProps/core.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>裕旺终检 iPad</dc:creator><dc:title>终检记录</dc:title><dcterms:created xsi:type="dcterms:W3CDTF">${new Date().toISOString()}</dcterms:created></cp:coreProperties>`);
    zip.file("docProps/app.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Excel</Application><AppVersion>16.0300</AppVersion></Properties>`);
    return zip.generateAsync({type:"blob",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",compression:"DEFLATE",compressionOptions:{level:6}});
  }

  root.FqcXlsx = { MOBILE_HEADERS, PHOTO_HEADERS, build };
})(window);
