import { zipSync, type Zippable } from 'fflate';

const enc = new TextEncoder();

// Crisp 160x48 mini bar-chart PNG badge for embedded image preservation demos & tests
const SAMPLE_PNG_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAKAAAAAwCAYAAACWqXFuAAAAz0lEQVR42u3bvRFAQBRGUSVoQhXKUQk16EATRApRgtwYYzDyTdfvCe4W8OYkX7BJP2y7dFfJ+czLKl0egAJQADqGABSAEoACUAJQACpQ2pXRAlAAAggggAIQQAABFIAAhsuKMVpvAFg37WMCEEAAAQQQQAABBNAIARBAAAEEEEAAvw8wr6ZoAQgggFbws1cwgAACCCCAAAIIoBFihAAIIIAAAggggAACCCCAVjCAAAIIIIAAAggggEaIf8ECUAJQAApAxxCAAlACUD8EKN3VAW6CoXlR/nvuAAAAAElFTkSuQmCC';

function base64ToBytes(b64: string): Uint8Array {
  if (typeof Buffer !== 'undefined') return new Uint8Array(Buffer.from(b64, 'base64'));
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

/**
 * Generates a realistic, fully compliant Microsoft Word (.docx) document containing:
 * - Windows standard fonts (微软雅黑 / 宋体 / Calibri / Times New Roman)
 * - Multi-level Headings (Heading1 / Heading2)
 * - Multi-run styled paragraphs (bold, color, italic, hyperlink)
 * - A shaded multi-column table with header row
 * - An embedded PNG image (word/media/image1.png)
 * - A protected Microsoft OMML math equation (<m:oMath>)
 * - A native header & footer
 * - Custom Microsoft extension attributes (mc:Ignorable, w14:paraId)
 */
export function createSampleDocx(): Uint8Array {
  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>`;

  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:eastAsia="宋体" w:hAnsi="Calibri"/>
        <w:sz w:val="22"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:after="160" w:line="320" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr>
      <w:spacing w:before="280" w:after="140"/>
      <w:outlineLvl w:val="0"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Calibri" w:eastAsia="微软雅黑" w:hAnsi="Calibri"/>
      <w:b/>
      <w:color w:val="1E293B"/>
      <w:sz w:val="36"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr>
      <w:spacing w:before="220" w:after="100"/>
      <w:outlineLvl w:val="1"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Calibri" w:eastAsia="微软雅黑" w:hAnsi="Calibri"/>
      <w:b/>
      <w:color w:val="2563EB"/>
      <w:sz w:val="28"/>
    </w:rPr>
  </w:style>
</w:styles>`;

  const fontTableXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:font w:name="宋体"/>
  <w:font w:name="微软雅黑"/>
  <w:font w:name="Calibri"/>
  <w:font w:name="Times New Roman"/>
</w:fonts>`;

  const header1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="right"/></w:pPr>
    <w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/></w:rPr><w:t>IntactOffice 无损兼容测试文档 · 2026 年度版</w:t></w:r>
  </w:p>
</w:hdr>`;

  const footer1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r><w:rPr><w:color w:val="94A3B8"/><w:sz w:val="18"/></w:rPr><w:t>机密文档 — 经 macOS 无损编辑后可安全发回 Windows Word</w:t></w:r>
  </w:p>
</w:ftr>`;

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:body>
    <w:p w14:paraId="10000001">
      <w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="center"/></w:pPr>
      <w:r><w:t>项目季度技术评审报告（2026 Q4）</w:t></w:r>
    </w:p>
    <w:p w14:paraId="10000002">
      <w:pPr><w:ind w:firstLine="440"/></w:pPr>
      <w:r><w:t>这是一份用于演示 </w:t></w:r>
      <w:r><w:rPr><w:b/><w:color w:val="DC2626"/></w:rPr><w:t>外科手术式无损编辑</w:t></w:r>
      <w:r><w:t> 的标准微软 Word 文档。你可以直接点击任意段落修改文字，或打开顶部「修订模式」写入微软原生红线修订痕迹——其余样式、页眉页脚、数学公式与图片都会逐字节原样保留。</w:t></w:r>
    </w:p>
    <w:p w14:paraId="10000003">
      <w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
      <w:r><w:t>一、核心里程碑与进度表</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblBorders>
          <w:top w:val="single" w:sz="4" w:color="CBD5E1"/>
          <w:left w:val="single" w:sz="4" w:color="CBD5E1"/>
          <w:bottom w:val="single" w:sz="4" w:color="CBD5E1"/>
          <w:right w:val="single" w:sz="4" w:color="CBD5E1"/>
          <w:insideH w:val="single" w:sz="4" w:color="E2E8F0"/>
          <w:insideV w:val="single" w:sz="4" w:color="E2E8F0"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid><w:gridCol w:w="3350"/><w:gridCol w:w="1600"/><w:gridCol w:w="3350"/></w:tblGrid>
      <w:tr>
        <w:trPr><w:tblHeader/></w:trPr>
        <w:tc><w:tcPr><w:shd w:val="clear" w:fill="EFF6FF"/></w:tcPr><w:p><w:r><w:rPr><w:b/><w:color w:val="1D4ED8"/></w:rPr><w:t>模块名称</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:shd w:val="clear" w:fill="EFF6FF"/></w:tcPr><w:p><w:r><w:rPr><w:b/><w:color w:val="1D4ED8"/></w:rPr><w:t>负责人</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:shd w:val="clear" w:fill="EFF6FF"/></w:tcPr><w:p><w:r><w:rPr><w:b/><w:color w:val="1D4ED8"/></w:rPr><w:t>当前状态</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>无损 XML 补丁内核</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>架构组</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:rPr><w:b/><w:color w:val="15803D"/></w:rPr><w:t>已完成并验证</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>原生修订模式 (Track Changes)</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>桌面端</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>试运行中（2026）</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p w14:paraId="10000004">
      <w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
      <w:r><w:t>二、受保护的微软原生态公式与图片</w:t></w:r>
    </w:p>
    <w:p w14:paraId="10000005">
      <w:r><w:t>系统响应时间模型如下：</w:t></w:r>
      <m:oMath><m:r><m:t>T(n) = O(n log n) + Δ_xml</m:t></m:r></m:oMath>
      <w:r><w:t>（公式节点会被自动锁定保护，修改周围文字绝不会损坏数学公式）。</w:t></w:r>
    </w:p>
    <w:p w14:paraId="10000006">
      <w:r><w:t>下方内嵌了一张示例 PNG 图片：</w:t></w:r>
      <w:r>
        <w:drawing>
          <wp:inline>
            <wp:extent cx="1524000" cy="457200"/>
            <wp:docPr id="1" name="SampleBadge"/>
            <a:graphic>
              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic>
                  <pic:nvPicPr><pic:cNvPr id="1" name="SampleBadge"/><pic:cNvPicPr/></pic:nvPicPr>
                  <pic:blipFill><a:blip r:embed="rId5"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
                  <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1524000" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
                </pic:pic>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId3"/>
      <w:footerReference w:type="default" r:id="rId4"/>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const payload: Zippable = {
    '[Content_Types].xml': enc.encode(contentTypes),
    '_rels/.rels': enc.encode(rootRels),
    'word/_rels/document.xml.rels': enc.encode(docRels),
    'word/styles.xml': enc.encode(stylesXml),
    'word/fontTable.xml': enc.encode(fontTableXml),
    'word/header1.xml': enc.encode(header1Xml),
    'word/footer1.xml': enc.encode(footer1Xml),
    'word/media/image1.png': base64ToBytes(SAMPLE_PNG_BASE64),
    'word/document.xml': enc.encode(documentXml),
  };

  return zipSync(payload);
}
