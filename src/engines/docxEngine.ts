import JSZip from 'jszip';
import mammoth from 'mammoth';
import type { JSONContent } from '@tiptap/react';
import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  ImageRun,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  UnderlineType,
  WidthType,
} from 'docx';

type DocChild = Paragraph | Table;

interface StyleDef {
  id: string;
  name: string;
  basedOn?: string;
  type: string;
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  headingLevel?: number;
}

const HIGHLIGHT_MAP: Record<string, string> = {
  yellow: '#fef08a',
  green: '#bbf7d0',
  cyan: '#a5f3fc',
  magenta: '#f5d0fe',
  blue: '#bfdbfe',
  red: '#fecaca',
  darkBlue: '#93c5fd',
  darkCyan: '#67e8f9',
  darkGreen: '#86efac',
  darkMagenta: '#e9d5ff',
  darkRed: '#fca5a5',
  darkYellow: '#fde047',
  darkGray: '#cbd5e1',
  lightGray: '#e2e8f0',
};

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getDirectChild(parent: Element | undefined, localName: string): Element | undefined {
  if (!parent) return undefined;
  return Array.from(parent.children).find((el) => el.localName === localName);
}

function getDirectChildren(parent: Element | undefined, localName: string): Element[] {
  if (!parent) return [];
  return Array.from(parent.children).filter((el) => el.localName === localName);
}

function getByLocalName(parent: Element | XMLDocument, localName: string): Element[] {
  return Array.from(parent.getElementsByTagName('*')).filter((el) => el.localName === localName);
}

function getAttr(el: Element | undefined, localName: string): string | null {
  if (!el) return null;
  for (const attr of Array.from(el.attributes)) {
    if (attr.localName === localName) return attr.value;
  }
  return null;
}

function parseHalfPt(el: Element | undefined): number | undefined {
  if (!el) return undefined;
  const sz = getDirectChild(el, 'sz') || getDirectChild(el, 'szCs');
  const val = Number(getAttr(sz, 'val') ?? 0);
  if (val > 0 && Number.isFinite(val)) {
    return Math.round((val / 2) * 10) / 10;
  }
  return undefined;
}

function parseBoolToggle(el: Element | undefined, localName: string): boolean | undefined {
  const child = getDirectChild(el, localName);
  if (!child) return undefined;
  const val = getAttr(child, 'val');
  if (val === '0' || val === 'false' || val === 'none') return false;
  return true;
}

function parseHexColor(val: string | null): string | undefined {
  if (!val) return undefined;
  const v = val.trim();
  if (!v || v.toLowerCase() === 'auto' || v.toLowerCase() === 'none') return undefined;
  if (/^[0-9a-fA-F]{6}$/.test(v)) return `#${v.toUpperCase()}`;
  return undefined;
}

function parseAlign(pPr: Element | undefined): 'left' | 'center' | 'right' | 'justify' | undefined {
  const jc = getDirectChild(pPr, 'jc');
  const val = getAttr(jc, 'val');
  if (!val) return undefined;
  if (val === 'center') return 'center';
  if (val === 'right' || val === 'end') return 'right';
  if (val === 'both' || val === 'distribute') return 'justify';
  if (val === 'left' || val === 'start') return 'left';
  return undefined;
}

function guessImageMime(path: string): string {
  const lower = path.toLowerCase();
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.webp')) return 'image/webp';
  if (lower.endsWith('.svg')) return 'image/svg+xml';
  return 'image/png';
}

function uint8ToDataUrl(bytes: Uint8Array, mime: string): string {
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return `data:${mime};base64,${btoa(binary)}`;
}

function resolveDocxPath(target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  if (target.startsWith('word/')) return target;
  const parts = ['word'];
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop();
    else if (seg && seg !== '.') parts.push(seg);
  }
  return parts.join('/');
}

/**
 * Full OOXML .docx reader that faithfully preserves exact pt font sizes (<w:sz>),
 * style inheritance (<w:styles>), alignments, colors, highlights, lists, images,
 * and compact tables with column widths/colspan/rowspan/shading.
 */
async function parseDocxOoxmlToHtml(bytes: Uint8Array): Promise<string | null> {
  const zip = await JSZip.loadAsync(bytes);
  const docXmlStr = await zip.file('word/document.xml')?.async('string');
  if (!docXmlStr) return null;

  const parser = new DOMParser();
  const docXml = parser.parseFromString(docXmlStr, 'application/xml');
  const body = getByLocalName(docXml, 'body')[0];
  if (!body) return null;

  // 1. Parse word/styles.xml for docDefaults & style inheritance
  let defaultFontSizePt = 10.5;
  let defaultColor = '#0F172A';
  const rawStyles = new Map<string, StyleDef>();

  const stylesXmlStr = await zip.file('word/styles.xml')?.async('string');
  if (stylesXmlStr) {
    const stylesDoc = parser.parseFromString(stylesXmlStr, 'application/xml');
    const docDefaults = getByLocalName(stylesDoc, 'docDefaults')[0];
    if (docDefaults) {
      const rPrDef = getByLocalName(docDefaults, 'rPr')[0];
      const sz = parseHalfPt(rPrDef);
      if (sz) defaultFontSizePt = sz;
      const clr = parseHexColor(getAttr(getDirectChild(rPrDef, 'color'), 'val'));
      if (clr) defaultColor = clr;
    }

    for (const st of getByLocalName(stylesDoc, 'style')) {
      const id = getAttr(st, 'styleId') || '';
      if (!id) continue;
      const type = getAttr(st, 'type') || 'paragraph';
      const name = getAttr(getDirectChild(st, 'name'), 'val') || id;
      const basedOn = getAttr(getDirectChild(st, 'basedOn'), 'val') || undefined;
      const rPr = getDirectChild(st, 'rPr');
      const pPr = getDirectChild(st, 'pPr');

      let headingLevel: number | undefined;
      const hMatch = name.match(/heading\s*([1-6])/i) || id.match(/^Heading([1-6])$/i);
      if (hMatch) headingLevel = Number(hMatch[1]);
      else {
        const outlineLvl = getAttr(getDirectChild(pPr, 'outlineLvl'), 'val');
        if (outlineLvl !== null && Number(outlineLvl) >= 0 && Number(outlineLvl) <= 5) {
          headingLevel = Number(outlineLvl) + 1;
        }
      }

      rawStyles.set(id, {
        id,
        name,
        basedOn,
        type,
        fontSizePt: parseHalfPt(rPr),
        bold: parseBoolToggle(rPr, 'b'),
        italic: parseBoolToggle(rPr, 'i'),
        color: parseHexColor(getAttr(getDirectChild(rPr, 'color'), 'val')),
        align: parseAlign(pPr),
        headingLevel,
      });
    }
  }

  const resolveStyle = (styleId?: string | null): StyleDef => {
    const merged: StyleDef = {
      id: styleId || '',
      name: '',
      type: 'paragraph',
      fontSizePt: defaultFontSizePt,
      color: defaultColor,
    };
    if (!styleId || !rawStyles.has(styleId)) return merged;

    const chain: StyleDef[] = [];
    const seen = new Set<string>();
    let cur: string | undefined = styleId;
    while (cur && rawStyles.has(cur) && !seen.has(cur)) {
      seen.add(cur);
      const stDef: StyleDef = rawStyles.get(cur)!;
      chain.unshift(stDef);
      cur = stDef.basedOn;
    }

    for (const s of chain) {
      if (s.fontSizePt !== undefined) merged.fontSizePt = s.fontSizePt;
      if (s.bold !== undefined) merged.bold = s.bold;
      if (s.italic !== undefined) merged.italic = s.italic;
      if (s.color !== undefined) merged.color = s.color;
      if (s.align !== undefined) merged.align = s.align;
      if (s.headingLevel !== undefined) merged.headingLevel = s.headingLevel;
    }
    return merged;
  };

  // 2. Parse word/numbering.xml for bullet vs ordered lists
  const numIdToKind = new Map<string, 'ul' | 'ol'>();
  const numXmlStr = await zip.file('word/numbering.xml')?.async('string');
  if (numXmlStr) {
    const numDoc = parser.parseFromString(numXmlStr, 'application/xml');
    const abstractMap = new Map<string, 'ul' | 'ol'>();
    for (const abs of getByLocalName(numDoc, 'abstractNum')) {
      const absId = getAttr(abs, 'abstractNumId');
      if (!absId) continue;
      const lvl0 = getDirectChild(abs, 'lvl');
      const numFmt = getAttr(getDirectChild(lvl0, 'numFmt'), 'val') || 'bullet';
      abstractMap.set(absId, numFmt === 'bullet' ? 'ul' : 'ol');
    }
    for (const num of getByLocalName(numDoc, 'num')) {
      const numId = getAttr(num, 'numId');
      const absRef = getAttr(getDirectChild(num, 'abstractNumId'), 'val');
      if (numId && absRef && abstractMap.has(absRef)) {
        numIdToKind.set(numId, abstractMap.get(absRef)!);
      }
    }
  }

  // 3. Parse word/_rels/document.xml.rels for embedded media
  const relMap = new Map<string, string>();
  const relsXmlStr = await zip.file('word/_rels/document.xml.rels')?.async('string');
  if (relsXmlStr) {
    const relsDoc = parser.parseFromString(relsXmlStr, 'application/xml');
    for (const rel of getByLocalName(relsDoc, 'Relationship')) {
      const id = getAttr(rel, 'Id');
      const target = getAttr(rel, 'Target');
      if (id && target) relMap.set(id, resolveDocxPath(target));
    }
  }

  const mediaCache = new Map<string, string>();
  const loadMedia = async (rId: string): Promise<string | null> => {
    const path = relMap.get(rId);
    if (!path) return null;
    if (mediaCache.has(path)) return mediaCache.get(path)!;
    const f = zip.file(path);
    if (!f) return null;
    const u8 = await f.async('uint8array');
    const url = uint8ToDataUrl(u8, guessImageMime(path));
    mediaCache.set(path, url);
    return url;
  };

  // Helper to convert a <w:p> into HTML
  const renderParagraph = async (
    pEl: Element,
    inTable: boolean,
  ): Promise<{ html: string; listKind?: 'ul' | 'ol' }> => {
    const pPr = getDirectChild(pEl, 'pPr');
    const pStyleId = getAttr(getDirectChild(pPr, 'pStyle'), 'val');
    const style = resolveStyle(pStyleId);
    const pRPr = getDirectChild(pPr, 'rPr');
    const pFontSize = parseHalfPt(pRPr) ?? style.fontSizePt ?? defaultFontSizePt;
    const pBold = parseBoolToggle(pRPr, 'b') ?? style.bold ?? false;
    const pItalic = parseBoolToggle(pRPr, 'i') ?? style.italic ?? false;
    const pColor = parseHexColor(getAttr(getDirectChild(pRPr, 'color'), 'val')) ?? style.color;
    const align = parseAlign(pPr) ?? style.align;

    const numPr = getDirectChild(pPr, 'numPr');
    let listKind: 'ul' | 'ol' | undefined;
    if (numPr && !inTable) {
      const numId = getAttr(getDirectChild(numPr, 'numId'), 'val');
      if (numId && numId !== '0') {
        listKind = numIdToKind.get(numId) ?? 'ul';
      }
    }

    const parts: string[] = [];

    const visitRunContainer = async (container: Element) => {
      for (const child of Array.from(container.children)) {
        if (child.localName === 'hyperlink' || child.localName === 'sdtContent' || child.localName === 'ins') {
          await visitRunContainer(child);
          continue;
        }
        if (child.localName !== 'r') continue;

        const rPr = getDirectChild(child, 'rPr');
        const rStyleId = getAttr(getDirectChild(rPr, 'rStyle'), 'val');
        const rStyle = rStyleId ? resolveStyle(rStyleId) : undefined;

        const szPt = parseHalfPt(rPr) ?? rStyle?.fontSizePt ?? pFontSize;
        const bold = parseBoolToggle(rPr, 'b') ?? rStyle?.bold ?? pBold;
        const italic = parseBoolToggle(rPr, 'i') ?? rStyle?.italic ?? pItalic;
        const uEl = getDirectChild(rPr, 'u');
        const underline = Boolean(uEl && getAttr(uEl, 'val') !== 'none');
        const strike = Boolean(parseBoolToggle(rPr, 'strike') || parseBoolToggle(rPr, 'dstrike'));
        const color =
          parseHexColor(getAttr(getDirectChild(rPr, 'color'), 'val')) ??
          rStyle?.color ??
          pColor;
        const hlName = getAttr(getDirectChild(rPr, 'highlight'), 'val');
        const hlColor = hlName ? HIGHLIGHT_MAP[hlName] : undefined;

        let runHtml = '';
        for (const rChild of Array.from(child.children)) {
          if (rChild.localName === 't') {
            runHtml += escapeHtml(rChild.textContent ?? '');
          } else if (rChild.localName === 'tab') {
            runHtml += '&nbsp;&nbsp;&nbsp;&nbsp;';
          } else if (rChild.localName === 'br' || rChild.localName === 'cr') {
            runHtml += '<br />';
          } else if (rChild.localName === 'drawing' || rChild.localName === 'pict') {
            const blip = getByLocalName(rChild, 'blip')[0] || getByLocalName(rChild, 'imagedata')[0];
            const embedId = getAttr(blip, 'embed') || getAttr(blip, 'id');
            if (embedId) {
              const src = await loadMedia(embedId);
              if (src) {
                const extent = getByLocalName(rChild, 'extent')[0];
                const cx = Number(getAttr(extent, 'cx') ?? 0);
                const widthPx = cx > 0 ? Math.min(640, Math.max(24, Math.round(cx / 9525))) : undefined;
                const widthAttr = widthPx ? ` width="${widthPx}"` : '';
                parts.push(`<img src="${src}"${widthAttr} />`);
              }
            }
          }
        }

        if (!runHtml) continue;

        const inlineStyles: string[] = [];
        if (szPt && Number.isFinite(szPt)) {
          inlineStyles.push(`font-size: ${szPt}pt`);
        }
        if (color && color.toUpperCase() !== '#000000' && color.toUpperCase() !== '#0F172A') {
          inlineStyles.push(`color: ${color}`);
        }

        let wrapped = runHtml;
        if (inlineStyles.length > 0) {
          wrapped = `<span style="${inlineStyles.join('; ')}">${wrapped}</span>`;
        }
        if (hlColor) wrapped = `<mark>${wrapped}</mark>`;
        if (strike) wrapped = `<s>${wrapped}</s>`;
        if (underline) wrapped = `<u>${wrapped}</u>`;
        if (italic) wrapped = `<em>${wrapped}</em>`;
        if (bold) wrapped = `<strong>${wrapped}</strong>`;
        parts.push(wrapped);
      }
    };

    await visitRunContainer(pEl);

    const inner = parts.join('') || '';
    const alignAttr = align && align !== 'left' ? ` style="text-align: ${align}"` : '';

    if (listKind) {
      return { html: `<li${alignAttr}><p${alignAttr}>${inner}</p></li>`, listKind };
    }
    if (!inTable && style.headingLevel && style.headingLevel >= 1 && style.headingLevel <= 6) {
      const tag = `h${style.headingLevel}`;
      return { html: `<${tag}${alignAttr}>${inner}</${tag}>` };
    }
    return { html: `<p${alignAttr}>${inner}</p>` };
  };

  // Helper to convert <w:tbl> into HTML table with accurate colspan/rowspan/shading/colwidths
  const renderTable = async (tblEl: Element): Promise<string> => {
    const tblGrid = getDirectChild(tblEl, 'tblGrid');
    const gridCols = getDirectChildren(tblGrid, 'gridCol').map((c) => Number(getAttr(c, 'w') ?? 0));
    const totalGridW = gridCols.reduce((a, b) => a + (b > 0 ? b : 0), 0);

    const trEls = getDirectChildren(tblEl, 'tr');
    interface ParsedCell {
      html: string;
      colspan: number;
      rowspan: number;
      bg?: string;
      isHeader: boolean;
      skip: boolean;
      widthPct?: number;
    }

    const matrix: ParsedCell[][] = [];
    const activeVMerge: Array<ParsedCell | null> = [];

    for (let rIdx = 0; rIdx < trEls.length; rIdx++) {
      const tr = trEls[rIdx];
      const trPr = getDirectChild(tr, 'trPr');
      const isRowHeader = Boolean(getDirectChild(trPr, 'tblHeader'));
      const rowCells: ParsedCell[] = [];
      let colCursor = 0;

      for (const tc of getDirectChildren(tr, 'tc')) {
        const tcPr = getDirectChild(tc, 'tcPr');
        const gridSpan = Math.max(1, Number(getAttr(getDirectChild(tcPr, 'gridSpan'), 'val') ?? 1));
        const vMergeEl = getDirectChild(tcPr, 'vMerge');
        const vMergeVal = vMergeEl ? getAttr(vMergeEl, 'val') : null;
        const isVContinue = Boolean(vMergeEl && vMergeVal !== 'restart');

        if (isVContinue && activeVMerge[colCursor]) {
          activeVMerge[colCursor]!.rowspan += 1;
          rowCells.push({
            html: '',
            colspan: gridSpan,
            rowspan: 1,
            isHeader: false,
            skip: true,
          });
          colCursor += gridSpan;
          continue;
        }

        const shd = getDirectChild(tcPr, 'shd');
        const bg = parseHexColor(getAttr(shd, 'fill'));
        const tcParagraphs: string[] = [];
        for (const tcChild of Array.from(tc.children)) {
          if (tcChild.localName === 'p') {
            const rendered = await renderParagraph(tcChild, true);
            tcParagraphs.push(rendered.html);
          } else if (tcChild.localName === 'tbl') {
            // Flatten nested tables neatly as paragraphs if present
            const nestedText = getByLocalName(tcChild, 't')
              .map((t) => t.textContent ?? '')
              .join(' ');
            if (nestedText.trim()) {
              tcParagraphs.push(`<p>${escapeHtml(nestedText)}</p>`);
            }
          }
        }

        let widthPct: number | undefined;
        if (totalGridW > 0 && colCursor < gridCols.length) {
          let spanW = 0;
          for (let k = 0; k < gridSpan && colCursor + k < gridCols.length; k++) {
            spanW += gridCols[colCursor + k] || 0;
          }
          if (spanW > 0) {
            widthPct = Math.round((spanW / totalGridW) * 1000) / 10;
          }
        }

        const cellObj: ParsedCell = {
          html: tcParagraphs.join('') || '<p></p>',
          colspan: gridSpan,
          rowspan: 1,
          bg: bg && bg.toUpperCase() !== '#FFFFFF' ? bg : undefined,
          isHeader: isRowHeader,
          skip: false,
          widthPct,
        };
        rowCells.push(cellObj);

        if (vMergeEl && vMergeVal === 'restart') {
          for (let k = 0; k < gridSpan; k++) activeVMerge[colCursor + k] = cellObj;
        } else {
          for (let k = 0; k < gridSpan; k++) activeVMerge[colCursor + k] = null;
        }
        colCursor += gridSpan;
      }
      matrix.push(rowCells);
    }

    const colgroupHtml =
      totalGridW > 0
        ? `<colgroup>${gridCols
            .map((w) => `<col style="width: ${Math.max(4, Math.round((w / totalGridW) * 1000) / 10)}%" />`)
            .join('')}</colgroup>`
        : '';

    const rowsHtml = matrix
      .map((row) => {
        const cellsHtml = row
          .filter((c) => !c.skip)
          .map((c) => {
            const tag = c.isHeader ? 'th' : 'td';
            const attrs: string[] = [];
            if (c.colspan > 1) attrs.push(`colspan="${c.colspan}"`);
            if (c.rowspan > 1) attrs.push(`rowspan="${c.rowspan}"`);
            const styles: string[] = [];
            if (c.bg) styles.push(`background-color: ${c.bg}`);
            if (c.widthPct && !colgroupHtml) styles.push(`width: ${c.widthPct}%`);
            if (styles.length > 0) attrs.push(`style="${styles.join('; ')}"`);
            return `<${tag}${attrs.length ? ' ' + attrs.join(' ') : ''}>${c.html}</${tag}>`;
          })
          .join('');
        return `<tr>${cellsHtml}</tr>`;
      })
      .join('');

    return `<table>${colgroupHtml}<tbody>${rowsHtml}</tbody></table>`;
  };

  // Walk body children, grouping consecutive list items into <ul>/<ol>
  const blocks: string[] = [];
  let openList: 'ul' | 'ol' | null = null;
  const closeList = () => {
    if (openList) {
      blocks.push(`</${openList}>`);
      openList = null;
    }
  };

  const processBlockContainer = async (container: Element) => {
    for (const child of Array.from(container.children)) {
      if (child.localName === 'p') {
        const { html, listKind } = await renderParagraph(child, false);
        if (listKind) {
          if (openList !== listKind) {
            closeList();
            blocks.push(`<${listKind}>`);
            openList = listKind;
          }
          blocks.push(html);
        } else {
          closeList();
          blocks.push(html);
        }
      } else if (child.localName === 'tbl') {
        closeList();
        blocks.push(await renderTable(child));
      } else if (child.localName === 'sdt') {
        const sdtContent = getDirectChild(child, 'sdtContent');
        if (sdtContent) await processBlockContainer(sdtContent);
      }
    }
  };

  await processBlockContainer(body);
  closeList();

  return blocks.join('') || '<p></p>';
}

export async function docxBytesToHtml(bytes: Uint8Array): Promise<{ html: string; warnings: string[] }> {
  try {
    const ooxmlHtml = await parseDocxOoxmlToHtml(bytes);
    if (ooxmlHtml && ooxmlHtml.trim().length > 0) {
      return { html: ooxmlHtml, warnings: [] };
    }
  } catch {
    // Fallback to mammoth if custom XML structure fails
  }
  const arrayBuffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  const result = await mammoth.convertToHtml({ arrayBuffer });
  return {
    html: result.value || '<p></p>',
    warnings: result.messages.map((m) => m.message),
  };
}

function normalizeHexColor(color?: string): string | undefined {
  if (!color) return undefined;
  const trimmed = color.trim();
  if (trimmed.startsWith('#')) {
    const hex = trimmed.slice(1);
    if (hex.length === 3) {
      return hex
        .split('')
        .map((c) => c + c)
        .join('')
        .toUpperCase();
    }
    if (hex.length === 6) return hex.toUpperCase();
  }
  const rgbMatch = trimmed.match(/rgb\(\s*(\d+),\s*(\d+),\s*(\d+)\s*\)/i);
  if (rgbMatch) {
    return [rgbMatch[1], rgbMatch[2], rgbMatch[3]]
      .map((v) => Number(v).toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase();
  }
  return undefined;
}

function parseFontSizeHalfPt(rawSize?: string): number | undefined {
  if (!rawSize) return undefined;
  const trimmed = rawSize.trim().toLowerCase();
  const ptMatch = trimmed.match(/^([0-9.]+)\s*pt$/);
  if (ptMatch) {
    const pt = Number(ptMatch[1]);
    if (Number.isFinite(pt) && pt > 0) return Math.round(pt * 2);
  }
  const pxMatch = trimmed.match(/^([0-9.]+)\s*px$/);
  if (pxMatch) {
    const px = Number(pxMatch[1]);
    if (Number.isFinite(px) && px > 0) return Math.round((px * 72) / 96 * 2);
  }
  const num = Number(trimmed);
  if (Number.isFinite(num) && num > 0) return Math.round(num * 2);
  return undefined;
}

function mapAlignment(align?: string): (typeof AlignmentType)[keyof typeof AlignmentType] | undefined {
  switch (align) {
    case 'center':
      return AlignmentType.CENTER;
    case 'right':
      return AlignmentType.RIGHT;
    case 'justify':
      return AlignmentType.JUSTIFIED;
    case 'left':
      return AlignmentType.LEFT;
    default:
      return undefined;
  }
}

function mapHeadingLevel(level?: number): (typeof HeadingLevel)[keyof typeof HeadingLevel] {
  switch (level) {
    case 1:
      return HeadingLevel.HEADING_1;
    case 2:
      return HeadingLevel.HEADING_2;
    case 3:
      return HeadingLevel.HEADING_3;
    case 4:
      return HeadingLevel.HEADING_4;
    case 5:
      return HeadingLevel.HEADING_5;
    default:
      return HeadingLevel.HEADING_6;
  }
}

function dataUrlToImageRun(src: string): ImageRun | null {
  const match = src.match(/^data:image\/(png|jpeg|jpg|gif);base64,(.+)$/i);
  if (!match) return null;
  const rawType = match[1].toLowerCase();
  const imgType: 'png' | 'jpg' | 'gif' = rawType === 'jpeg' ? 'jpg' : (rawType as 'png' | 'jpg' | 'gif');
  const binary = atob(match[2]);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return new ImageRun({
    data: bytes,
    type: imgType,
    transformation: {
      width: 420,
      height: 280,
    },
  });
}

function convertInlineNodes(nodes?: JSONContent[]): (TextRun | ImageRun)[] {
  if (!nodes || nodes.length === 0) return [];
  const runs: (TextRun | ImageRun)[] = [];

  for (const node of nodes) {
    if (node.type === 'text') {
      const marks = node.marks ?? [];
      let bold = false;
      let italics = false;
      let underline: { type: (typeof UnderlineType)[keyof typeof UnderlineType] } | undefined;
      let strike = false;
      let color: string | undefined;
      let size: number | undefined;
      let highlight: 'yellow' | undefined;

      for (const mark of marks) {
        if (mark.type === 'bold') bold = true;
        if (mark.type === 'italic') italics = true;
        if (mark.type === 'underline') underline = { type: UnderlineType.SINGLE };
        if (mark.type === 'strike') strike = true;
        if (mark.type === 'textStyle') {
          if (mark.attrs?.color) {
            color = normalizeHexColor(String(mark.attrs.color));
          }
          if (mark.attrs?.fontSize) {
            size = parseFontSizeHalfPt(String(mark.attrs.fontSize));
          }
        }
        if (mark.type === 'highlight') {
          highlight = 'yellow';
        }
      }

      runs.push(
        new TextRun({
          text: node.text ?? '',
          bold,
          italics,
          underline,
          strike,
          color,
          size,
          highlight,
        }),
      );
    } else if (node.type === 'hardBreak') {
      runs.push(new TextRun({ text: '', break: 1 }));
    } else if (node.type === 'image' && typeof node.attrs?.src === 'string') {
      const imgRun = dataUrlToImageRun(node.attrs.src);
      if (imgRun) runs.push(imgRun);
    }
  }
  return runs;
}

function convertBlockNodes(
  nodes: JSONContent[] | undefined,
  listContext?: { kind: 'bullet' | 'ordered'; level: number },
): DocChild[] {
  if (!nodes) return [];
  const output: DocChild[] = [];

  for (const node of nodes) {
    switch (node.type) {
      case 'heading': {
        output.push(
          new Paragraph({
            heading: mapHeadingLevel(Number(node.attrs?.level ?? 1)),
            alignment: mapAlignment(node.attrs?.textAlign as string | undefined),
            children: convertInlineNodes(node.content),
          }),
        );
        break;
      }

      case 'paragraph': {
        const runs = convertInlineNodes(node.content);
        if (listContext?.kind === 'bullet') {
          output.push(
            new Paragraph({
              alignment: mapAlignment(node.attrs?.textAlign as string | undefined),
              bullet: { level: Math.min(listContext.level, 4) },
              children: runs,
            }),
          );
        } else if (listContext?.kind === 'ordered') {
          output.push(
            new Paragraph({
              alignment: mapAlignment(node.attrs?.textAlign as string | undefined),
              numbering: { reference: 'default-ordered', level: Math.min(listContext.level, 4) },
              children: runs,
            }),
          );
        } else {
          output.push(
            new Paragraph({
              alignment: mapAlignment(node.attrs?.textAlign as string | undefined),
              children: runs,
            }),
          );
        }
        break;
      }

      case 'bulletList': {
        const nextLevel = listContext ? listContext.level + 1 : 0;
        for (const item of node.content ?? []) {
          output.push(...convertBlockNodes(item.content, { kind: 'bullet', level: nextLevel }));
        }
        break;
      }

      case 'orderedList': {
        const nextLevel = listContext ? listContext.level + 1 : 0;
        for (const item of node.content ?? []) {
          output.push(...convertBlockNodes(item.content, { kind: 'ordered', level: nextLevel }));
        }
        break;
      }

      case 'blockquote': {
        for (const child of node.content ?? []) {
          if (child.type === 'paragraph') {
            output.push(
              new Paragraph({
                indent: { left: 480 },
                border: {
                  left: { color: '3B82F6', size: 12, space: 8, style: BorderStyle.SINGLE },
                },
                children: convertInlineNodes(child.content),
              }),
            );
          } else {
            output.push(...convertBlockNodes([child]));
          }
        }
        break;
      }

      case 'image': {
        if (typeof node.attrs?.src === 'string') {
          const imgRun = dataUrlToImageRun(node.attrs.src);
          if (imgRun) {
            output.push(new Paragraph({ children: [imgRun] }));
          }
        }
        break;
      }

      case 'horizontalRule': {
        output.push(
          new Paragraph({
            border: {
              bottom: { color: 'CBD5E1', size: 6, space: 1, style: BorderStyle.SINGLE },
            },
            children: [],
          }),
        );
        break;
      }

      case 'table': {
        const rows: TableRow[] = [];
        for (const rowNode of node.content ?? []) {
          if (rowNode.type !== 'tableRow') continue;
          const cells: TableCell[] = [];
          for (const cellNode of rowNode.content ?? []) {
            const isHeader = cellNode.type === 'tableHeader';
            const customBg = normalizeHexColor(cellNode.attrs?.backgroundColor as string | undefined);
            const columnSpan = Number(cellNode.attrs?.colspan ?? 1);
            const rowSpan = Number(cellNode.attrs?.rowspan ?? 1);
            const cellParagraphs = convertBlockNodes(cellNode.content).filter(
              (c): c is Paragraph => c instanceof Paragraph,
            );
            cells.push(
              new TableCell({
                columnSpan: columnSpan > 1 ? columnSpan : undefined,
                rowSpan: rowSpan > 1 ? rowSpan : undefined,
                margins: { top: 60, bottom: 60, left: 90, right: 90 },
                shading: customBg
                  ? { fill: customBg, type: ShadingType.CLEAR, color: 'auto' }
                  : isHeader
                    ? { fill: 'F1F5F9', type: ShadingType.CLEAR, color: 'auto' }
                    : undefined,
                borders: {
                  top: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                  bottom: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                  left: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                  right: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                },
                children: cellParagraphs.length > 0 ? cellParagraphs : [new Paragraph({ text: '' })],
              }),
            );
          }
          if (cells.length > 0) {
            rows.push(new TableRow({ children: cells }));
          }
        }
        if (rows.length > 0) {
          output.push(
            new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows,
            }),
          );
        }
        break;
      }

      default:
        if (node.content) {
          output.push(...convertBlockNodes(node.content, listContext));
        }
    }
  }

  return output;
}

export async function tiptapJsonToDocxBytes(docJson: JSONContent): Promise<Uint8Array> {
  const children = convertBlockNodes(docJson.content);
  const doc = new Document({
    numbering: {
      config: [
        {
          reference: 'default-ordered',
          levels: [0, 1, 2, 3, 4].map((level) => ({
            level,
            format: 'decimal',
            text: `%${level + 1}.`,
            alignment: AlignmentType.START,
            style: {
              paragraph: {
                indent: { left: 720 * (level + 1), hanging: 360 },
              },
            },
          })),
        },
      ],
    },
    sections: [
      {
        properties: {},
        children: children.length > 0 ? children : [new Paragraph({ text: '' })],
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  return new Uint8Array(await blob.arrayBuffer());
}
