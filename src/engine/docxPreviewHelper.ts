import JSZip from 'jszip';
import {
  W_NS,
  getDirectChildByLocalName,
  getElementsByWName,
  getOrCreateWChild,
  parseXml,
  serializeXml,
  setWAttr,
} from './xmlUtils';

const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';

function findAllByLocalName(root: Element | Document, localName: string): Element[] {
  const all = root.getElementsByTagName('*');
  const out: Element[] = [];
  for (let i = 0; i < all.length; i++) {
    if (all[i].localName === localName) out.push(all[i]);
  }
  return out;
}

/**
 * Preview-only OOXML normalizer for docx-preview in the browser.
 * NEVER modifies the user's real or downloaded .docx file!
 *
 * Fixes two well-known docx-preview rendering gaps so web preview matches Microsoft Word:
 * 1. Floating DrawingML textboxes (<mc:AlternateContent><mc:Choice Requires="wps"><wps:txbx>)
 *    on official IPB covers (Title, Name/NIM, Faculty/Bogor/Year) are unwrapped in-place into
 *    clean flow paragraphs so docx-preview renders all cover text cleanly.
 * 2. Floating centered images (<wp:anchor><wp:positionH><wp:align>center</wp:align>...<wp:wrapNone/>)
 *    such as the 2.5 x 2.5 cm Cover IPB Logo are converted to centered <wp:inline> images so
 *    docx-preview centers them accurately instead of pinning them to x=0.
 */
export async function prepareDocxBufferForWebPreview(
  arrayBuffer: ArrayBuffer,
): Promise<ArrayBuffer> {
  try {
    const zip = await JSZip.loadAsync(arrayBuffer.slice(0));
    const docFile = zip.file('word/document.xml');
    if (!docFile) return arrayBuffer;

    const xml = await docFile.async('string');
    if (!xml.includes('txbxContent') && !xml.includes(':anchor') && !xml.includes(':spacing')) {
      return arrayBuffer;
    }

    const doc = parseXml(xml);
    const body = getElementsByWName(doc, 'body')[0];
    if (!body) return arrayBuffer;

    let modified = false;

    // 0. Calibrate Word's natural Times New Roman single-line metric (WinAscent+WinDescent = 1.15x)
    // docx-preview maps w:line="240" (1.0 spasi) literally to CSS line-height: 1.00 (15% tighter than Word!).
    // Scaling auto line-height by 1.15 ONLY in the preview buffer makes web preview match Microsoft Word!
    const calibrateSpacingNodes = (rootDoc: Document): boolean => {
      let changed = false;
      const spacings = getElementsByWName(rootDoc, 'spacing');
      for (const sp of spacings) {
        const lineStr = sp.getAttribute('w:line') || sp.getAttribute('line');
        if (!lineStr) continue;
        const rule = (sp.getAttribute('w:lineRule') || sp.getAttribute('lineRule') || 'auto').toLowerCase();
        if (rule !== 'auto') continue;
        const lineNum = Number(lineStr);
        if (!Number.isNaN(lineNum) && lineNum >= 180 && lineNum <= 600) {
          setWAttr(sp, 'line', String(Math.round(lineNum * 1.15)));
          changed = true;
        }
      }
      return changed;
    };

    if (calibrateSpacingNodes(doc)) {
      modified = true;
    }

    const stylesFile = zip.file('word/styles.xml');
    if (stylesFile) {
      try {
        const stylesDoc = parseXml(await stylesFile.async('string'));
        if (calibrateSpacingNodes(stylesDoc)) {
          zip.file('word/styles.xml', serializeXml(stylesDoc));
          modified = true;
        }
      } catch {
        // ignore malformed styles.xml
      }
    }

    // Walk direct <w:p> children of <w:body> (safe snapshot because we may insert siblings)
    const bodyChildren = Array.from(body.childNodes).filter(
      (n): n is Element => n.nodeType === 1 && (n as Element).localName === 'p',
    );

    // Only unwrap floating shapes/textboxes on the first 40 top-level paragraphs (Cover & front matter)
    // plus any paragraph that contains ONLY an <mc:AlternateContent> textbox (no outer text)
    for (let idx = 0; idx < bodyChildren.length; idx++) {
      const p = bodyChildren[idx];
      const pRawHasAlt = findAllByLocalName(p, 'AlternateContent').length > 0;
      const anchors = findAllByLocalName(p, 'anchor');

      // 1. Convert centered floating <wp:anchor> pictures (e.g. Cover IPB Logo) into centered <wp:inline>
      if (anchors.length > 0 && idx < 35) {
        for (const anchor of anchors) {
          // Only convert pure pictures (<a:blip>), NOT textboxes (<wps:txbx>)
          const hasBlip = findAllByLocalName(anchor, 'blip').length > 0;
          const hasTxbx = findAllByLocalName(anchor, 'txbxContent').length > 0;
          if (!hasBlip || hasTxbx) continue;

          const posH = findAllByLocalName(anchor, 'positionH')[0];
          const alignEl = posH ? findAllByLocalName(posH, 'align')[0] : null;
          const isCentered = alignEl?.textContent?.trim() === 'center';
          if (!isCentered) continue;

          const extent = findAllByLocalName(anchor, 'extent')[0];
          const docPr = findAllByLocalName(anchor, 'docPr')[0];
          const graphic = findAllByLocalName(anchor, 'graphic')[0];
          if (!extent || !graphic || !anchor.parentNode) continue;

          const inline = doc.createElementNS(WP_NS, 'wp:inline');
          inline.setAttribute('distT', '0');
          inline.setAttribute('distB', '0');
          inline.setAttribute('distL', '0');
          inline.setAttribute('distR', '0');
          inline.appendChild(extent.cloneNode(true));
          if (docPr) inline.appendChild(docPr.cloneNode(true));
          inline.appendChild(graphic.cloneNode(true));
          anchor.parentNode.replaceChild(inline, anchor);

          // Center the host paragraph
          const pPr = getOrCreateWChild(doc, p, 'pPr', true);
          const jc = getOrCreateWChild(doc, pPr, 'jc');
          setWAttr(jc, 'val', 'center');
          modified = true;
        }
      }

      // 2. Unwrap <mc:AlternateContent> DrawingML textboxes into clean in-flow paragraphs
      if (pRawHasAlt && idx < 45) {
        const altNodes = findAllByLocalName(p, 'AlternateContent');
        const extractedParas: Element[] = [];

        for (const alt of altNodes) {
          const choice = findAllByLocalName(alt, 'Choice')[0];
          const sourceRoot = choice || alt;
          const txbx = findAllByLocalName(sourceRoot, 'txbxContent')[0];
          if (!txbx) continue;

          const innerPs = Array.from(txbx.childNodes).filter(
            (n): n is Element => n.nodeType === 1 && (n as Element).localName === 'p',
          );
          for (const innerP of innerPs) {
            const innerText = getElementsByWName(innerP, 't')
              .map((t) => t.textContent || '')
              .join('')
              .trim();
            if (!innerText) continue;

            const cloned = innerP.cloneNode(true) as Element;
            // Strip vertical textDirection artifacts if any, and ensure compact single spacing
            const cPPr = getDirectChildByLocalName(cloned, 'pPr');
            if (cPPr) {
              const td = getDirectChildByLocalName(cPPr, 'textDirection');
              if (td) cPPr.removeChild(td);
              const sp = getOrCreateWChild(doc, cPPr, 'spacing');
              setWAttr(sp, 'line', '276');
              setWAttr(sp, 'lineRule', 'auto');
              setWAttr(sp, 'before', '0');
              setWAttr(sp, 'after', '40');
            }
            extractedParas.push(cloned);
          }

          // Remove the AlternateContent node from its parent run so fallback doesn't collide
          if (alt.parentNode) {
            alt.parentNode.removeChild(alt);
          }
        }

        if (extractedParas.length > 0 && p.parentNode) {
          // Insert extracted textbox paragraphs cleanly right before `p`
          for (const ep of extractedParas) {
            // Ensure black color if inherited color was red placeholder metadata
            const runs = getElementsByWName(ep, 'r');
            for (const r of runs) {
              const rPr = getOrCreateWChild(doc, r, 'rPr', true);
              const color = getDirectChildByLocalName(rPr, 'color');
              if (!color) {
                const cEl = doc.createElementNS(W_NS, 'w:color');
                setWAttr(cEl, 'val', '000000');
                rPr.appendChild(cEl);
              }
            }
            p.parentNode.insertBefore(ep, p);
          }
          // If the host paragraph is now empty, remove it to avoid extra blank spacer lines
          const remainingText = getElementsByWName(p, 't')
            .map((t) => t.textContent || '')
            .join('')
            .trim();
          const remainingDrawing = findAllByLocalName(p, 'drawing').length > 0;
          if (!remainingText && !remainingDrawing) {
            p.parentNode.removeChild(p);
          }
          modified = true;
        }
      }
    }

    if (!modified) return arrayBuffer;
    zip.file('word/document.xml', serializeXml(doc));
    return await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
  } catch {
    return arrayBuffer;
  }
}
