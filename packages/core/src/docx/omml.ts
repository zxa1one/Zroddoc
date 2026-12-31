import { escapeXmlAttr, escapeXmlText, findChild, findChildren, getAttr, type XmlElement } from '../xml/surgicalXml.js';

/**
 * Pure TypeScript OMML (<m:oMath> / <m:oMathPara>) -> Semantic HTML renderer.
 * Renders fractions, superscripts, subscripts, radicals, n-ary sums/integrals,
 * matrices, delimiters, and accents cleanly at 60/120 FPS without mutating a
 * single byte of the protected original <m:oMath> XML.
 */

function renderChildren(el: XmlElement): string {
  return el.children.map(renderOmmlNode).join('');
}

function renderOmmlNode(node: XmlElement): string {
  const ln = node.localName;

  if (ln === 'r') {
    const tNodes = findChildren(node, 't');
    const text = tNodes.map((t) => t.directText).join('');
    if (!text) return '';
    // Keep operators/digits upright, italicize single Latin variables
    const escaped = escapeXmlText(text);
    const props = findChild(node, 'm:rPr');
    const normal = props && findChild(props, 'm:nor');
    const isPlain = Boolean(normal && !/^(0|false|off)$/.test(getAttr(normal, 'val') ?? '')) ||
      /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u.test(text) || /^[0-9.,+\-−=<>≤≥≠±×÷·()[\]{}\s:;]+$/.test(text);
    return isPlain
      ? `<span class="omml-op">${escaped}</span>`
      : `<span class="omml-var">${escaped}</span>`;
  }

  if (ln === 'f') {
    const num = findChild(node, 'num');
    const den = findChild(node, 'den');
    return (
      `<span class="omml-frac">` +
      `<span class="omml-num">${num ? renderChildren(num) : ''}</span>` +
      `<span class="omml-den">${den ? renderChildren(den) : ''}</span>` +
      `</span>`
    );
  }

  if (ln === 'sSup') {
    const e = findChild(node, 'e');
    const sup = findChild(node, 'sup');
    return `<span class="omml-script">${e ? renderChildren(e) : ''}<sup class="omml-sup">${sup ? renderChildren(sup) : ''}</sup></span>`;
  }

  if (ln === 'sSub') {
    const e = findChild(node, 'e');
    const sub = findChild(node, 'sub');
    return `<span class="omml-script">${e ? renderChildren(e) : ''}<sub class="omml-sub">${sub ? renderChildren(sub) : ''}</sub></span>`;
  }

  if (ln === 'sSubSup') {
    const e = findChild(node, 'e');
    const sub = findChild(node, 'sub');
    const sup = findChild(node, 'sup');
    return (
      `<span class="omml-script">${e ? renderChildren(e) : ''}` +
      `<span class="omml-subsup"><span class="omml-sup">${sup ? renderChildren(sup) : ''}</span><span class="omml-sub">${sub ? renderChildren(sub) : ''}</span></span>` +
      `</span>`
    );
  }

  if (ln === 'rad') {
    const deg = findChild(node, 'deg');
    const e = findChild(node, 'e');
    const degHtml = deg ? renderChildren(deg).trim() : '';
    return (
      `<span class="omml-rad">` +
      (degHtml ? `<sup class="omml-rad-deg">${degHtml}</sup>` : '') +
      `<span class="omml-rad-sym">√</span><span class="omml-rad-body">${e ? renderChildren(e) : ''}</span>` +
      `</span>`
    );
  }

  if (ln === 'nary') {
    const pr = findChild(node, 'naryPr');
    const chrEl = pr ? findChild(pr, 'chr') : undefined;
    const sym = escapeXmlText((chrEl ? getAttr(chrEl, 'val') : undefined) || '∫');
    const sub = findChild(node, 'sub');
    const sup = findChild(node, 'sup');
    const e = findChild(node, 'e');
    const subHtml = sub ? renderChildren(sub) : '';
    const supHtml = sup ? renderChildren(sup) : '';
    return (
      `<span class="omml-nary">` +
      `<span class="omml-nary-op">` +
      (supHtml ? `<span class="omml-nary-sup">${supHtml}</span>` : '') +
      `<span class="omml-nary-sym">${sym}</span>` +
      (subHtml ? `<span class="omml-nary-sub">${subHtml}</span>` : '') +
      `</span>` +
      `<span class="omml-nary-body">${e ? renderChildren(e) : ''}</span>` +
      `</span>`
    );
  }

  if (ln === 'd') {
    const pr = findChild(node, 'dPr');
    const begEl = pr ? findChild(pr, 'begChr') : undefined;
    const endEl = pr ? findChild(pr, 'endChr') : undefined;
    const sepEl = pr ? findChild(pr, 'sepChr') : undefined;
    const beg = escapeXmlText((begEl ? getAttr(begEl, 'val') : undefined) ?? '(');
    const end = escapeXmlText((endEl ? getAttr(endEl, 'val') : undefined) ?? ')');
    const sep = escapeXmlText((sepEl ? getAttr(sepEl, 'val') : undefined) ?? ',');
    const elems = findChildren(node, 'e').map(renderChildren).join(`<span class="omml-op">${sep}</span>`);
    return `<span class="omml-delim"><span class="omml-paren">${beg}</span>${elems}<span class="omml-paren">${end}</span></span>`;
  }

  if (ln === 'm') {
    const rows = findChildren(node, 'mr')
      .map(
        (mr) =>
          `<span class="omml-mr">${findChildren(mr, 'e')
            .map((e) => `<span class="omml-mc">${renderChildren(e)}</span>`)
            .join('')}</span>`,
      )
      .join('');
    return `<span class="omml-matrix">${rows}</span>`;
  }

  if (ln === 'acc') {
    const pr = findChild(node, 'accPr');
    const chrEl = pr ? findChild(pr, 'chr') : undefined;
    const acc = escapeXmlAttr((chrEl ? getAttr(chrEl, 'val') : undefined) || '̂');
    const e = findChild(node, 'e');
    return `<span class="omml-acc" data-acc="${acc}">${e ? renderChildren(e) : ''}</span>`;
  }

  if (ln === 'bar') {
    const e = findChild(node, 'e');
    const props = findChild(node, 'barPr');
    const pos = props && findChild(props, 'pos');
    const bottom = pos && getAttr(pos, 'val') === 'bot';
    return `<span class="omml-bar${bottom ? ' omml-bar-bottom' : ''}">${e ? renderChildren(e) : ''}</span>`;
  }

  if (ln === 'func') {
    const fName = findChild(node, 'fName');
    const e = findChild(node, 'e');
    return `<span class="omml-func"><span class="omml-fn">${fName ? renderChildren(fName) : ''}</span>${e ? renderChildren(e) : ''}</span>`;
  }

  if (ln === 'limLow' || ln === 'limUpp') {
    const e = findChild(node, 'e');
    const lim = findChild(node, 'lim');
    return `<span class="omml-lim${ln === 'limUpp' ? ' omml-upper' : ''}">${e ? renderChildren(e) : ''}<span class="omml-lim-sub">${lim ? renderChildren(lim) : ''}</span></span>`;
  }

  if (ln === 'eqArr') {
    return '<span class="omml-array">' + findChildren(node, 'e')
      .map(e => '<span>' + renderChildren(e) + '</span>').join('') + '</span>';
  }

  if (ln.endsWith('Pr')) return '';
  return renderChildren(node);
}

export function renderOmmlToHtml(mathEl: XmlElement): string {
  const inner = renderOmmlNode(mathEl).trim();
  if (!inner) return '<span class="omml-var">公式</span>';
  const isDisplay = mathEl.localName === 'oMathPara';
  return `<span class="omml-expr ${isDisplay ? 'omml-display' : ''}">${inner}</span>`;
}
