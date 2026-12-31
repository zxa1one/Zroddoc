import { zipSync, type Zippable } from 'fflate';

export type DocxTemplateKind = 'blank' | 'thesis' | 'report';

const enc = new TextEncoder();

function buildPackage(opts: {
  bodyXml: string;
  headerText?: string;
  footerText?: string;
  commentsXml?: string;
}): Uint8Array {
  const hasHeader = Boolean(opts.headerText);
  const hasFooter = Boolean(opts.footerText);
  const hasComments = Boolean(opts.commentsXml);

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>
  ${hasHeader ? '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' : ''}
  ${hasFooter ? '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' : ''}
  ${hasComments ? '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>' : ''}
</Types>`;

  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>
  ${hasHeader ? '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>' : ''}
  ${hasFooter ? '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>' : ''}
  ${hasComments ? '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>' : ''}
</Relationships>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/>
        <w:sz w:val="24"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:after="120" w:line="360" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:spacing w:before="280" w:after="140"/><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="黑体" w:hAnsi="Times New Roman"/><w:b/><w:color w:val="111827"/><w:sz w:val="36"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:spacing w:before="220" w:after="100"/><w:outlineLvl w:val="1"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="黑体" w:hAnsi="Times New Roman"/><w:b/><w:color w:val="1E293B"/><w:sz w:val="28"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:spacing w:before="160" w:after="80"/><w:outlineLvl w:val="2"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="微软雅黑" w:hAnsi="Times New Roman"/><w:b/><w:color w:val="334155"/><w:sz w:val="26"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading4">
    <w:name w:val="heading 4"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:spacing w:before="120" w:after="60"/><w:outlineLvl w:val="3"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="微软雅黑" w:hAnsi="Times New Roman"/><w:b/><w:color w:val="475569"/><w:sz w:val="24"/></w:rPr>
  </w:style>
</w:styles>`;

  const fontTableXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:font w:name="宋体"/>
  <w:font w:name="黑体"/>
  <w:font w:name="微软雅黑"/>
  <w:font w:name="Times New Roman"/>
  <w:font w:name="Calibri"/>
</w:fonts>`;

  const sectPr = `<w:sectPr>
    ${hasHeader ? '<w:headerReference w:type="default" r:id="rId3"/>' : ''}
    ${hasFooter ? '<w:footerReference w:type="default" r:id="rId4"/>' : ''}
    <w:pgSz w:w="11906" w:h="16838"/>
    <w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="720" w:footer="720" w:gutter="0"/>
  </w:sectPr>`;

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <w:body>
    ${opts.bodyXml}
    ${sectPr}
  </w:body>
</w:document>`;

  const payload: Zippable = {
    '[Content_Types].xml': enc.encode(contentTypes),
    '_rels/.rels': enc.encode(rootRels),
    'word/_rels/document.xml.rels': enc.encode(docRels),
    'word/styles.xml': enc.encode(stylesXml),
    'word/fontTable.xml': enc.encode(fontTableXml),
    'word/document.xml': enc.encode(documentXml),
  };

  if (hasHeader) {
    payload['word/header1.xml'] = enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/></w:rPr><w:t>${opts.headerText}</w:t></w:r></w:p></w:hdr>`,
    );
  }
  if (hasFooter) {
    payload['word/footer1.xml'] = enc.encode(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:color w:val="94A3B8"/><w:sz w:val="18"/></w:rPr><w:t>${opts.footerText}</w:t></w:r></w:p></w:ftr>`,
    );
  }
  if (hasComments) {
    payload['word/comments.xml'] = enc.encode(opts.commentsXml!);
  }

  return zipSync(payload);
}

export function createBlankDocx(): Uint8Array {
  return buildPackage({ bodyXml: '<w:p><w:r><w:t></w:t></w:r></w:p>' });
}

export function createNewDocx(template: DocxTemplateKind = 'blank'): Uint8Array {
  if (template === 'blank') return createBlankDocx();

  if (template === 'thesis') {
    return buildPackage({
      headerText: '学术论文模板 · 中文宋体 / 英文 Times New Roman',
      footerText: '— IntactOffice 标准论文无损模板 —',
      commentsXml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="1" w:author="导师批注" w:date="2026-12-29T11:00:00Z"><w:p><w:r><w:t>摘要部分建议补充核心实验对比指标（如加速比与误差率）。</w:t></w:r></w:p></w:comment></w:comments>`,
      bodyXml: `
        <w:p><w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="center"/></w:pPr><w:r><w:t>基于外科手术式 XML 补丁的跨平台无损文档编辑研究</w:t></w:r></w:p>
        <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:color w:val="4B5563"/></w:rPr><w:t>作者姓名　｜　计算机科学与技术学院　｜　2026 年 12 月</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>摘　要</w:t></w:r></w:p>
        <w:p><w:pPr><w:ind w:firstLine="480"/></w:pPr><w:commentRangeStart w:id="1"/><w:r><w:t>针对 macOS 与 Windows 平台间办公文档相互编辑时容易出现版式偏移与结构丢失的问题，本文提出一种字符区间级无损补丁方法，在保持原始 OOXML 样式表、公式与宏逐字节不变的前提下实现毫秒级局部编辑。</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>1. 引言与核心公式</w:t></w:r></w:p>
        <w:p><w:pPr><w:ind w:firstLine="480"/></w:pPr><w:r><w:t>文档补丁复杂度可由下式精确刻画：</w:t></w:r><m:oMath><m:r><m:t xml:space="preserve">E(n) = </m:t></m:r><m:f><m:num><m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr><m:sub><m:r><m:t>i=1</m:t></m:r></m:sub><m:sup><m:r><m:t>k</m:t></m:r></m:sup><m:e><m:r><m:t>|Δ</m:t></m:r><m:sSub><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sub><m:r><m:t>i</m:t></m:r></m:sub></m:sSub><m:r><m:t>|</m:t></m:r></m:e></m:nary></m:num><m:den><m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:sSup><m:e><m:r><m:t>n</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup><m:r><m:t xml:space="preserve"> + 1</m:t></m:r></m:e></m:rad></m:den></m:f></m:oMath><w:r><w:t>，其中 k 为实际修改段落数。</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>2. 实验对比（标准三线表）</w:t></w:r></w:p>
        <w:tbl>
          <w:tblPr>
            <w:tblW w:w="9000" w:type="dxa"/>
            <w:tblBorders>
              <w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>
              <w:left w:val="none"/>
              <w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
            </w:tblBorders>
          </w:tblPr>
          <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
          <w:tr>
            <w:trPr><w:tblHeader/></w:trPr>
            <w:tc><w:tcPr><w:tcBorders><w:bottom w:val="single" w:sz="6" w:color="000000"/></w:tcBorders></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>方案</w:t></w:r></w:p></w:tc>
            <w:tc><w:tcPr><w:tcBorders><w:bottom w:val="single" w:sz="6" w:color="000000"/></w:tcBorders></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>滑动帧率</w:t></w:r></w:p></w:tc>
            <w:tc><w:tcPr><w:tcBorders><w:bottom w:val="single" w:sz="6" w:color="000000"/></w:tcBorders></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>未改组件保真度</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>传统转换式编辑器</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>60 FPS</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>部分重排</w:t></w:r></w:p></w:tc>
          </w:tr>
          <w:tr>
            <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>IntactOffice</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>60 / 120 FPS</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>100% (SHA-256)</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>
        <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>3. 结论与展望</w:t></w:r></w:p>
        <w:p><w:pPr><w:ind w:firstLine="480"/></w:pPr><w:r><w:t>按 Enter 可直接拆分新段落，在表格内按 Tab 可顺滑跳转单元格，完成后可直接导出 PDF 或无损保存发回 Windows。</w:t></w:r></w:p>
      `,
    });
  }

  // 'report'
  return buildPackage({
    headerText: '项目周报 / 阶段汇报',
    footerText: '内部汇报材料 · 请勿外传',
    bodyXml: `
      <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>项目阶段进展汇报（2026）</w:t></w:r></w:p>
      <w:p><w:r><w:rPr><w:color w:val="64748B"/></w:rPr><w:t>汇报人：填写姓名　｜　日期：2026-12-29</w:t></w:r></w:p>
      <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>一、核心结论</w:t></w:r></w:p>
      <w:p><w:r><w:t>本周已完成关键里程碑验收，整体进度符合预期，无阻断性风险。</w:t></w:r></w:p>
      <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>二、任务清单</w:t></w:r></w:p>
      <w:tbl>
        <w:tblPr>
          <w:tblW w:w="9000" w:type="dxa"/>
          <w:tblBorders>
            <w:top w:val="single" w:sz="4" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:color="CBD5E1"/>
            <w:bottom w:val="single" w:sz="4" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:color="CBD5E1"/>
            <w:insideH w:val="single" w:sz="4" w:color="E2E8F0"/><w:insideV w:val="single" w:sz="4" w:color="E2E8F0"/>
          </w:tblBorders>
        </w:tblPr>
        <w:tblGrid><w:gridCol w:w="3600"/><w:gridCol w:w="2400"/><w:gridCol w:w="3000"/></w:tblGrid>
        <w:tr><w:trPr><w:tblHeader/></w:trPr>
          <w:tc><w:tcPr><w:shd w:val="clear" w:fill="EFF6FF"/></w:tcPr><w:p><w:r><w:rPr><w:b/><w:color w:val="1D4ED8"/></w:rPr><w:t>事项</w:t></w:r></w:p></w:tc>
          <w:tc><w:tcPr><w:shd w:val="clear" w:fill="EFF6FF"/></w:tcPr><w:p><w:r><w:rPr><w:b/><w:color w:val="1D4ED8"/></w:rPr><w:t>状态</w:t></w:r></w:p></w:tc>
          <w:tc><w:tcPr><w:shd w:val="clear" w:fill="EFF6FF"/></w:tcPr><w:p><w:r><w:rPr><w:b/><w:color w:val="1D4ED8"/></w:rPr><w:t>备注</w:t></w:r></w:p></w:tc>
        </w:tr>
        <w:tr>
          <w:tc><w:p><w:r><w:t>核心模块交付</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:rPr><w:b/><w:color w:val="15803D"/></w:rPr><w:t>已完成</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>通过全部回归测试</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
      <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>三、下周计划</w:t></w:r></w:p>
      <w:p><w:r><w:t>继续推进性能优化与用户反馈修复。</w:t></w:r></w:p>
    `,
  });
}
