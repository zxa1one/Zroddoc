import { applyXmlPatches, parseXml, type XmlElement } from '../xml/surgicalXml.js';

// ECMA-376, transitional wml.xsd. Restrict ordering to a property fragment being
// written. Unknown extension elements, attributes and all other parts stay intact.
const sequence: Record<string, string> = {
  pPr: 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange',
  rPr: 'ins del moveFrom moveTo rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange',
  sectPr: 'headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange',
  tblPr: 'tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange',
  tcPr: 'cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark headers cellIns cellDel cellMerge tcPrChange',
  tblBorders: 'top start left bottom end right insideH insideV',
  tcBorders: 'top start left bottom end right insideH insideV tl2br tr2bl',
  numbering: 'numPicBullet abstractNum num numIdMacAtCleanup',
};

const ranks = new Map(Object.entries(sequence).map(([parent, names]) => [
  parent, new Map(names.split(' ').map((name, i) => ['w:' + name, i])),
]));

function rank(parent: XmlElement, name: string) {
  return ranks.get(parent.localName)?.get(name) ?? -1;
}

export function positionForChild(parent: XmlElement, name: string) {
  const target = rank(parent, name);
  return parent.children.find(el => rank(parent, el.name) > target)?.start ?? parent.closeTagStart;
}

export function orderedProperties(fragment: string) {
  const root = parseXml(fragment).root;
  if (!root) throw new Error('无法读取 Word 格式属性。');
  const known = root.children.filter(c => rank(root, c.name) >= 0);
  const sorted = [...known].sort((a, b) => rank(root, a.name) - rank(root, b.name));
  return applyXmlPatches(fragment, known.flatMap((child, i) => child === sorted[i] ? [] : [{
    start: child.start, end: child.end, replacement: fragment.slice(sorted[i].start, sorted[i].end),
  }]));
}

/** Use the actual end of the element, including for <root/> followed by a newline. */
export function appendChildXml(xml: string, node: XmlElement, content: string) {
  const patch = node.selfClosing
    ? { start: node.openTagEnd - 2, end: node.end, replacement: '>' + content + '</' + node.name + '>' }
    : { start: node.closeTagStart, end: node.closeTagStart, replacement: content };
  return applyXmlPatches(xml, [patch]);
}
