import JSZip from 'jszip';

export interface PptRun {
  text: string;
  fontSizePt: number;
  bold: boolean;
  italic: boolean;
  color: string;
}

export interface PptParagraph {
  text: string;
  runs?: PptRun[];
  align: 'left' | 'center' | 'right';
  fontSizePt: number;
  bold: boolean;
  italic: boolean;
  color: string;
  lineHeight?: number;
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  bullet?: boolean;
}

export interface PptTextElement {
  kind: 'text';
  id: string;
  originalSpId?: string;
  text: string;
  paragraphs: PptParagraph[];
  /** Percentage of slide width/height (0..100) */
  x: number;
  y: number;
  w: number;
  h: number;
  rotation: number;
  fontSize: number; // primary pt
  bold: boolean;
  color: string; // #RRGGBB
  align: 'left' | 'center' | 'right';
  vAlign: 'top' | 'middle' | 'bottom';
  wrapMode?: 'square' | 'none';
  autofit?: 'norm' | 'shape' | 'none';
  paddingPt?: { t: number; r: number; b: number; l: number };
  fillColor?: string; // #RRGGBB or rgba
  borderColor?: string;
  shapeGeom: 'rect' | 'roundRect' | 'ellipse';
  hasText: boolean;
  fromMaster?: boolean;
  modified?: boolean;
  geomModified?: boolean;
  isNew?: boolean;
}

export interface PptImageElement {
  kind: 'image';
  id: string;
  originalSpId?: string;
  originalRelId?: string;
  originalMediaPath?: string;
  src: string; // data URL
  x: number;
  y: number;
  w: number;
  h: number;
  rotation: number;
  fromMaster?: boolean;
  isNew?: boolean;
  imageReplaced?: boolean;
  geomModified?: boolean;
}

export interface PptTableCell {
  text: string;
  fillColor?: string;
  color: string;
  bold: boolean;
  fontSizePt: number;
  colSpan?: number;
  rowSpan?: number;
  skip?: boolean;
}

export interface PptTableElement {
  kind: 'table';
  id: string;
  originalSpId?: string;
  x: number;
  y: number;
  w: number;
  h: number;
  colWidthPcts?: number[];
  rows: PptTableCell[][];
  modified?: boolean;
}

export type PptElement = PptTextElement | PptImageElement | PptTableElement;

export interface PptSlideModel {
  id: string;
  originalSlidePath?: string;
  sourceSlidePath?: string;
  background: string; // #RRGGBB
  backgroundImage?: string; // data URL if slide/layout/master has bg image
  backgroundModified?: boolean;
  /** Read-only background graphics from slideMaster / slideLayout */
  masterElements: PptElement[];
  /** Editable slide elements in exact Z-order */
  elements: PptElement[];
  deletedSpIds: string[];
}

export interface PptDeckData {
  slideWidthEmu: number;
  slideHeightEmu: number;
  slideWidthPt: number;
  slideHeightPt: number;
  aspectRatio: number;
  slides: PptSlideModel[];
}

interface BoxEmu {
  x: number;
  y: number;
  cx: number;
  cy: number;
  rot: number;
}

interface Transform2D {
  offX: number;
  offY: number;
  scaleX: number;
  scaleY: number;
}

interface LevelStyle {
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  align?: 'left' | 'center' | 'right';
}

type LevelStyleMap = Record<number, LevelStyle>;

interface MasterTxStyles {
  title: LevelStyleMap;
  body: LevelStyleMap;
  other: LevelStyleMap;
}

interface PlaceholderDefault {
  box?: BoxEmu;
  levelStyles?: LevelStyleMap;
  fontSizePt?: number;
  bold?: boolean;
  color?: string;
  align?: 'left' | 'center' | 'right';
}

const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';

const IDENTITY_TRANSFORM: Transform2D = { offX: 0, offY: 0, scaleX: 1, scaleY: 1 };

function parseXml(xmlStr: string): Document {
  return new DOMParser().parseFromString(xmlStr, 'application/xml');
}

function serializeXml(doc: Document): string {
  return new XMLSerializer().serializeToString(doc);
}

function getElementsByLocalName(parent: Element | Document, localName: string): Element[] {
  return Array.from(parent.getElementsByTagName('*')).filter((el) => el.localName === localName);
}

function getDirectChildByLocalName(parent: Element, localName: string): Element | undefined {
  return Array.from(parent.children).find((el) => el.localName === localName);
}

function getDirectChildrenByLocalName(parent: Element, localName: string): Element[] {
  return Array.from(parent.children).filter((el) => el.localName === localName);
}

function resolveRelativePath(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = baseDir.split('/').filter(Boolean);
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop();
    else if (seg && seg !== '.') parts.push(seg);
  }
  return parts.join('/');
}

function guessImageMime(path: string): string {
  const lower = path.toLowerCase();
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.svg')) return 'image/svg+xml';
  if (lower.endsWith('.webp')) return 'image/webp';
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

function parseDataUrl(dataUrl: string): { ext: string; mime: string; bytes: Uint8Array } | null {
  const match = dataUrl.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
  if (!match) return null;
  const mime = match[1];
  const ext = mime.includes('jpeg') || mime.includes('jpg') ? 'jpg' : mime.includes('gif') ? 'gif' : 'png';
  const binary = atob(match[2]);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return { ext, mime, bytes };
}

function mapAlignFromPpt(algn?: string | null): 'left' | 'center' | 'right' {
  if (algn === 'ctr') return 'center';
  if (algn === 'r') return 'right';
  return 'left';
}

function mapAlignToPpt(align: 'left' | 'center' | 'right'): string {
  if (align === 'center') return 'ctr';
  if (align === 'right') return 'r';
  return 'l';
}

function cleanHex(hex: string): string {
  return hex.replace('#', '').toUpperCase().padEnd(6, '0').slice(0, 6);
}

function applyLumTintShade(hex: string, colorEl: Element): string {
  const clean = cleanHex(hex);
  let r = parseInt(clean.slice(0, 2), 16);
  let g = parseInt(clean.slice(2, 4), 16);
  let b = parseInt(clean.slice(4, 6), 16);

  const lumModEl = getDirectChildByLocalName(colorEl, 'lumMod');
  const lumOffEl = getDirectChildByLocalName(colorEl, 'lumOff');
  const tintEl = getDirectChildByLocalName(colorEl, 'tint');
  const shadeEl = getDirectChildByLocalName(colorEl, 'shade');

  if (tintEl) {
    const val = Number(tintEl.getAttribute('val') ?? 100000) / 100000;
    r = Math.round(r * val + 255 * (1 - val));
    g = Math.round(g * val + 255 * (1 - val));
    b = Math.round(b * val + 255 * (1 - val));
  }
  if (shadeEl) {
    const val = Number(shadeEl.getAttribute('val') ?? 100000) / 100000;
    r = Math.round(r * val);
    g = Math.round(g * val);
    b = Math.round(b * val);
  }
  if (lumModEl || lumOffEl) {
    const mod = lumModEl ? Number(lumModEl.getAttribute('val') ?? 100000) / 100000 : 1;
    const off = lumOffEl ? Number(lumOffEl.getAttribute('val') ?? 0) / 100000 : 0;
    r = Math.max(0, Math.min(255, Math.round(r * mod + 255 * off)));
    g = Math.max(0, Math.min(255, Math.round(g * mod + 255 * off)));
    b = Math.max(0, Math.min(255, Math.round(b * mod + 255 * off)));
  }

  return (
    '#' +
    [r, g, b]
      .map((v) => Math.max(0, Math.min(255, v)).toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase()
  );
}

function resolveColorFromContainer(
  container: Element | undefined,
  themeColors: Record<string, string>,
): string | undefined {
  if (!container) return undefined;
  const srgb = getElementsByLocalName(container, 'srgbClr')[0];
  if (srgb?.getAttribute('val')) {
    return applyLumTintShade(srgb.getAttribute('val')!, srgb);
  }
  const scheme = getElementsByLocalName(container, 'schemeClr')[0];
  if (scheme?.getAttribute('val')) {
    const key = scheme.getAttribute('val')!;
    const mapped = themeColors[key] || themeColors[key.toLowerCase()];
    if (mapped) return applyLumTintShade(mapped, scheme);
  }
  const sys = getElementsByLocalName(container, 'sysClr')[0];
  if (sys?.getAttribute('lastClr')) {
    return applyLumTintShade(sys.getAttribute('lastClr')!, sys);
  }
  return undefined;
}

function extractFillColor(
  spPr: Element | undefined,
  themeColors: Record<string, string>,
): string | undefined {
  if (!spPr) return undefined;
  if (getDirectChildByLocalName(spPr, 'noFill')) return undefined;
  const solidFill = getDirectChildByLocalName(spPr, 'solidFill');
  if (solidFill) return resolveColorFromContainer(solidFill, themeColors);
  const gradFill = getDirectChildByLocalName(spPr, 'gradFill');
  if (gradFill) {
    const gs = getElementsByLocalName(gradFill, 'gs')[0];
    if (gs) return resolveColorFromContainer(gs, themeColors);
  }
  return undefined;
}

function extractBoxEmu(spPr: Element | undefined, transform: Transform2D): BoxEmu | null {
  if (!spPr) return null;
  const xfrm = getDirectChildByLocalName(spPr, 'xfrm');
  if (!xfrm) return null;
  const off = getDirectChildByLocalName(xfrm, 'off');
  const ext = getDirectChildByLocalName(xfrm, 'ext');
  if (!off || !ext) return null;

  const ox = Number(off.getAttribute('x') ?? 0);
  const oy = Number(off.getAttribute('y') ?? 0);
  const ecx = Number(ext.getAttribute('cx') ?? 0);
  const ecy = Number(ext.getAttribute('cy') ?? 0);
  if (ecx <= 0 || ecy <= 0) return null;

  const rotRaw = Number(xfrm.getAttribute('rot') ?? 0);
  const rot = rotRaw ? Math.round(rotRaw / 60000) : 0;

  return {
    x: transform.offX + ox * transform.scaleX,
    y: transform.offY + oy * transform.scaleY,
    cx: ecx * transform.scaleX,
    cy: ecy * transform.scaleY,
    rot,
  };
}

function composeGroupTransform(grpSpPr: Element | undefined, parent: Transform2D): Transform2D {
  if (!grpSpPr) return parent;
  const xfrm = getDirectChildByLocalName(grpSpPr, 'xfrm');
  if (!xfrm) return parent;
  const off = getDirectChildByLocalName(xfrm, 'off');
  const ext = getDirectChildByLocalName(xfrm, 'ext');
  const chOff = getDirectChildByLocalName(xfrm, 'chOff');
  const chExt = getDirectChildByLocalName(xfrm, 'chExt');
  if (!off || !ext || !chOff || !chExt) return parent;

  const gx = Number(off.getAttribute('x') ?? 0);
  const gy = Number(off.getAttribute('y') ?? 0);
  const gcx = Number(ext.getAttribute('cx') ?? 0);
  const gcy = Number(ext.getAttribute('cy') ?? 0);
  const cx = Number(chOff.getAttribute('x') ?? 0);
  const cy = Number(chOff.getAttribute('y') ?? 0);
  const ccx = Number(chExt.getAttribute('cx') ?? 0);
  const ccy = Number(chExt.getAttribute('cy') ?? 0);

  if (gcx <= 0 || gcy <= 0 || ccx <= 0 || ccy <= 0) return parent;

  const localScaleX = gcx / ccx;
  const localScaleY = gcy / ccy;
  const worldScaleX = parent.scaleX * localScaleX;
  const worldScaleY = parent.scaleY * localScaleY;
  const worldOffX = parent.offX + (gx - cx * localScaleX) * parent.scaleX;
  const worldOffY = parent.offY + (gy - cy * localScaleY) * parent.scaleY;

  return {
    offX: worldOffX,
    offY: worldOffY,
    scaleX: worldScaleX,
    scaleY: worldScaleY,
  };
}

function getRelsPathForPart(partPath: string): string {
  const idx = partPath.lastIndexOf('/');
  const dir = idx >= 0 ? partPath.slice(0, idx) : '';
  const file = idx >= 0 ? partPath.slice(idx + 1) : partPath;
  return dir ? `${dir}/_rels/${file}.rels` : `_rels/${file}.rels`;
}

function getDirOfPart(partPath: string): string {
  const idx = partPath.lastIndexOf('/');
  return idx >= 0 ? partPath.slice(0, idx) : '';
}

async function readRelsMap(zip: JSZip, partPath: string): Promise<Map<string, { target: string; type: string }>> {
  const map = new Map<string, { target: string; type: string }>();
  const relsPath = getRelsPathForPart(partPath);
  const str = await zip.file(relsPath)?.async('string');
  if (!str) return map;
  const doc = parseXml(str);
  const baseDir = getDirOfPart(partPath);
  for (const rel of getElementsByLocalName(doc, 'Relationship')) {
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    const type = rel.getAttribute('Type') || '';
    if (id && target) {
      map.set(id, { target: resolveRelativePath(baseDir, target), type });
    }
  }
  return map;
}

function parseThemeColors(themeDoc: Document | null): Record<string, string> {
  const defaults: Record<string, string> = {
    dk1: '#000000',
    lt1: '#FFFFFF',
    dk2: '#1F2937',
    lt2: '#F1F5F9',
    accent1: '#2563EB',
    accent2: '#EA580C',
    accent3: '#64748B',
    accent4: '#D97706',
    accent5: '#0284C7',
    accent6: '#059669',
    hlink: '#2563EB',
    folHlink: '#7C3AED',
  };
  if (themeDoc) {
    const clrScheme = getElementsByLocalName(themeDoc, 'clrScheme')[0];
    if (clrScheme) {
      for (const child of Array.from(clrScheme.children)) {
        const srgb = getElementsByLocalName(child, 'srgbClr')[0];
        const sys = getElementsByLocalName(child, 'sysClr')[0];
        const val = srgb?.getAttribute('val') || sys?.getAttribute('lastClr');
        if (val) defaults[child.localName] = `#${cleanHex(val)}`;
      }
    }
  }
  defaults.tx1 = defaults.dk1;
  defaults.bg1 = defaults.lt1;
  defaults.tx2 = defaults.dk2;
  defaults.bg2 = defaults.lt2;
  return defaults;
}

function extractLevelStyleFromPPr(
  pPr: Element | undefined,
  themeColors: Record<string, string>,
): LevelStyle {
  const style: LevelStyle = {};
  if (!pPr) return style;
  const algn = pPr.getAttribute('algn');
  if (algn) style.align = mapAlignFromPpt(algn);
  const defRPr = getDirectChildByLocalName(pPr, 'defRPr');
  if (defRPr) {
    const sz = Number(defRPr.getAttribute('sz') ?? 0);
    if (sz > 0) style.fontSizePt = Math.round((sz / 100) * 10) / 10;
    const b = defRPr.getAttribute('b');
    if (b === '1' || b === 'true') style.bold = true;
    else if (b === '0' || b === 'false') style.bold = false;
    const it = defRPr.getAttribute('i');
    if (it === '1' || it === 'true') style.italic = true;
    else if (it === '0' || it === 'false') style.italic = false;
    const c = resolveColorFromContainer(defRPr, themeColors);
    if (c) style.color = c;
  }
  return style;
}

function extractLevelStyleMap(
  container: Element | undefined,
  themeColors: Record<string, string>,
): LevelStyleMap {
  const map: LevelStyleMap = {};
  if (!container) return map;
  const defPPr = getDirectChildByLocalName(container, 'defPPr');
  if (defPPr) {
    map[-1] = extractLevelStyleFromPPr(defPPr, themeColors);
  }
  for (let lvl = 1; lvl <= 9; lvl++) {
    const el = getDirectChildByLocalName(container, `lvl${lvl}pPr`);
    if (el) {
      map[lvl - 1] = extractLevelStyleFromPPr(el, themeColors);
    }
  }
  return map;
}

function parseMasterTxStyles(
  masterDoc: Document | null,
  themeColors: Record<string, string>,
): MasterTxStyles {
  if (!masterDoc) return { title: {}, body: {}, other: {} };
  const txStyles = getElementsByLocalName(masterDoc, 'txStyles')[0];
  if (!txStyles) return { title: {}, body: {}, other: {} };
  return {
    title: extractLevelStyleMap(getDirectChildByLocalName(txStyles, 'titleStyle'), themeColors),
    body: extractLevelStyleMap(getDirectChildByLocalName(txStyles, 'bodyStyle'), themeColors),
    other: extractLevelStyleMap(getDirectChildByLocalName(txStyles, 'otherStyle'), themeColors),
  };
}

function applyLevelStyle(target: Required<LevelStyle>, src?: LevelStyle) {
  if (!src) return;
  if (src.fontSizePt !== undefined) target.fontSizePt = src.fontSizePt;
  if (src.bold !== undefined) target.bold = src.bold;
  if (src.italic !== undefined) target.italic = src.italic;
  if (src.color !== undefined) target.color = src.color;
  if (src.align !== undefined) target.align = src.align;
}

function applyLevelStyleMap(target: Required<LevelStyle>, map: LevelStyleMap | undefined, lvl: number) {
  if (!map) return;
  applyLevelStyle(target, map[-1]);
  applyLevelStyle(target, map[lvl] ?? map[0]);
}

function extractPlaceholderMap(
  doc: Document | null,
  themeColors: Record<string, string>,
): Map<string, PlaceholderDefault> {
  const map = new Map<string, PlaceholderDefault>();
  if (!doc) return map;

  const spTree = getElementsByLocalName(doc, 'spTree')[0];
  if (!spTree) return map;

  const visit = (container: Element, tf: Transform2D) => {
    for (const child of Array.from(container.children)) {
      if (child.localName === 'grpSp') {
        const nextTf = composeGroupTransform(getDirectChildByLocalName(child, 'grpSpPr'), tf);
        visit(child, nextTf);
      } else if (child.localName === 'sp') {
        const ph = getElementsByLocalName(child, 'ph')[0];
        if (!ph) continue;
        const phType = ph.getAttribute('type') || '';
        const phIdx = ph.getAttribute('idx') || '';
        const box = extractBoxEmu(getDirectChildByLocalName(child, 'spPr'), tf) ?? undefined;

        const txBody = getDirectChildByLocalName(child, 'txBody');
        const lstStyle = txBody ? getDirectChildByLocalName(txBody, 'lstStyle') : undefined;
        const levelStyles = extractLevelStyleMap(lstStyle, themeColors);

        let fontSizePt = levelStyles[0]?.fontSizePt;
        let bold = levelStyles[0]?.bold;
        let color = levelStyles[0]?.color;
        let align = levelStyles[0]?.align;

        if (txBody) {
          const firstP = getDirectChildByLocalName(txBody, 'p');
          const firstPPr = firstP ? getDirectChildByLocalName(firstP, 'pPr') : undefined;
          const firstRPr = firstP ? getElementsByLocalName(firstP, 'rPr')[0] : undefined;
          const fallbackPr =
            (firstPPr ? getDirectChildByLocalName(firstPPr, 'defRPr') : undefined) || firstRPr;
          if (fallbackPr) {
            const sz = Number(fallbackPr.getAttribute('sz') ?? 0);
            if (!fontSizePt && sz > 0) fontSizePt = Math.round((sz / 100) * 10) / 10;
            if (bold === undefined && fallbackPr.getAttribute('b') === '1') bold = true;
            if (!color) {
              const c = resolveColorFromContainer(fallbackPr, themeColors);
              if (c) color = c;
            }
          }
          if (!align && firstPPr?.getAttribute('algn')) {
            align = mapAlignFromPpt(firstPPr.getAttribute('algn'));
          }
        }

        const entry: PlaceholderDefault = { box, levelStyles, fontSizePt, bold, color, align };
        if (phIdx) map.set(`idx:${phIdx}`, entry);
        if (phType) map.set(`type:${phType}`, entry);
        if (phType && phIdx) map.set(`both:${phType}:${phIdx}`, entry);
      }
    }
  };

  visit(spTree, IDENTITY_TRANSFORM);
  return map;
}

const BLANK_SLIDE_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">
  <p:cSld>
    <p:bg>
      <p:bgPr>
        <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
        <a:effectLst/>
      </p:bgPr>
    </p:bg>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;

export class PptxSession {
  private zip: JSZip;
  private slideWidthEmu: number;
  private slideHeightEmu: number;

  private constructor(zip: JSZip, slideWidthEmu: number, slideHeightEmu: number) {
    this.zip = zip;
    this.slideWidthEmu = slideWidthEmu;
    this.slideHeightEmu = slideHeightEmu;
  }

  static async load(bytes: Uint8Array): Promise<{ session: PptxSession; deck: PptDeckData }> {
    const zip = await JSZip.loadAsync(bytes);

    let slideWidthEmu = 9144000;
    let slideHeightEmu = 5143500;
    const slidePaths: string[] = [];

    // Load default theme colors
    const defaultThemeFile =
      zip.file('ppt/theme/theme1.xml') ||
      Object.values(zip.files).find((f) => /^ppt\/theme\/theme\d+\.xml$/i.test(f.name));
    const defaultThemeDoc = defaultThemeFile ? parseXml(await defaultThemeFile.async('string')) : null;
    const themeColors = parseThemeColors(defaultThemeDoc);

    // Media cache so shared logos/backgrounds aren't base64-encoded repeatedly
    const mediaCache = new Map<string, string>();
    const loadMediaDataUrl = async (mediaPath: string): Promise<string | null> => {
      if (mediaCache.has(mediaPath)) return mediaCache.get(mediaPath)!;
      const f = zip.file(mediaPath);
      if (!f) return null;
      const buf = await f.async('uint8array');
      const url = uint8ToDataUrl(buf, guessImageMime(mediaPath));
      mediaCache.set(mediaPath, url);
      return url;
    };

    const presXmlStr = await zip.file('ppt/presentation.xml')?.async('string');
    const presRels = await readRelsMap(zip, 'ppt/presentation.xml');
    let presDefaultStyles: LevelStyleMap = {};

    if (presXmlStr) {
      const presDoc = parseXml(presXmlStr);
      const defaultTextStyle = getElementsByLocalName(presDoc, 'defaultTextStyle')[0];
      if (defaultTextStyle) {
        presDefaultStyles = extractLevelStyleMap(defaultTextStyle, themeColors);
      }
      const sldSz = getElementsByLocalName(presDoc, 'sldSz')[0];
      if (sldSz) {
        const cx = Number(sldSz.getAttribute('cx'));
        const cy = Number(sldSz.getAttribute('cy'));
        if (cx > 0 && cy > 0) {
          slideWidthEmu = cx;
          slideHeightEmu = cy;
        }
      }

      for (const sldId of getElementsByLocalName(presDoc, 'sldId')) {
        const rId =
          sldId.getAttributeNS(NS_R, 'id') ||
          sldId.getAttribute('r:id') ||
          sldId.getAttribute('id');
        if (rId && presRels.has(rId)) {
          slidePaths.push(presRels.get(rId)!.target);
        }
      }
    }

    if (slidePaths.length === 0) {
      const found = Object.keys(zip.files)
        .filter((f) => /^ppt\/slides\/slide\d+\.xml$/i.test(f))
        .sort((a, b) => {
          const na = Number(a.match(/slide(\d+)\.xml/i)?.[1] ?? 0);
          const nb = Number(b.match(/slide(\d+)\.xml/i)?.[1] ?? 0);
          return na - nb;
        });
      slidePaths.push(...found);
    }

    // Helper to extract background color or background image from a slide/layout/master doc
    const extractBackground = async (
      doc: Document | null,
      rels: Map<string, { target: string; type: string }>,
    ): Promise<{ color?: string; image?: string }> => {
      if (!doc) return {};
      const bgEl = getElementsByLocalName(doc, 'bg')[0];
      if (!bgEl) return {};
      const blip = getElementsByLocalName(bgEl, 'blip')[0];
      const embedId = blip?.getAttributeNS(NS_R, 'embed') || blip?.getAttribute('r:embed');
      if (embedId && rels.has(embedId)) {
        const imgUrl = await loadMediaDataUrl(rels.get(embedId)!.target);
        if (imgUrl) return { image: imgUrl };
      }
      const bgPr = getDirectChildByLocalName(bgEl, 'bgPr');
      const bgRef = getDirectChildByLocalName(bgEl, 'bgRef');
      const color =
        extractFillColor(bgPr, themeColors) || resolveColorFromContainer(bgRef, themeColors);
      return { color };
    };

    // Helper to parse spTree into Z-ordered PptElements (supports recursive grpSp, shapes, pics, tables)
    const parseSpTreeElements = async (
      doc: Document,
      rels: Map<string, { target: string; type: string }>,
      slideIdx: number,
      layoutPhMap: Map<string, PlaceholderDefault>,
      masterPhMap: Map<string, PlaceholderDefault>,
      masterTxStyles: MasterTxStyles,
      fromMaster: boolean,
    ): Promise<PptElement[]> => {
      const spTree = getElementsByLocalName(doc, 'spTree')[0];
      if (!spTree) return [];
      const elements: PptElement[] = [];
      let seq = 0;

      const lookupPlaceholder = (
        map: Map<string, PlaceholderDefault>,
        phType: string,
        phIdx: string,
      ): PlaceholderDefault | undefined => {
        const keys = [
          phType && phIdx ? `both:${phType}:${phIdx}` : '',
          phIdx ? `idx:${phIdx}` : '',
          phType ? `type:${phType}` : '',
        ].filter(Boolean);
        for (const k of keys) {
          if (map.has(k)) return map.get(k);
        }
        return undefined;
      };

      const visitContainer = async (container: Element, tf: Transform2D) => {
        for (const child of Array.from(container.children)) {
          if (child.localName === 'grpSp') {
            const nextTf = composeGroupTransform(getDirectChildByLocalName(child, 'grpSpPr'), tf);
            await visitContainer(child, nextTf);
            continue;
          }

          if (child.localName === 'sp') {
            const ph = getElementsByLocalName(child, 'ph')[0];
            // Skip placeholder template shapes when rendering background master/layout layer
            if (fromMaster && ph) continue;

            const phType = ph?.getAttribute('type') || '';
            const phIdx = ph?.getAttribute('idx') || '';
            const layoutPh = ph ? lookupPlaceholder(layoutPhMap, phType, phIdx) : undefined;
            const masterPh = ph ? lookupPlaceholder(masterPhMap, phType, phIdx) : undefined;

            const cNvPr = getElementsByLocalName(child, 'cNvPr')[0];
            const spId = cNvPr?.getAttribute('id') || `sp-${slideIdx}-${seq}`;

            const spPr = getDirectChildByLocalName(child, 'spPr');
            let box = extractBoxEmu(spPr, tf) || layoutPh?.box || masterPh?.box || null;

            // Shape style (<p:style><a:fontRef> & <a:fillRef>)
            const spStyle = getDirectChildByLocalName(child, 'style');
            const fontRef = spStyle ? getDirectChildByLocalName(spStyle, 'fontRef') : undefined;
            const fontRefColor = resolveColorFromContainer(fontRef, themeColors);
            const fillRef = spStyle ? getDirectChildByLocalName(spStyle, 'fillRef') : undefined;
            const fillRefIdx = Number(fillRef?.getAttribute('idx') ?? 0);
            const fillRefColor = fillRefIdx > 0 ? resolveColorFromContainer(fillRef, themeColors) : undefined;

            // Shape fill, border, geometry
            const fillColor = extractFillColor(spPr, themeColors) ?? (spPr && getDirectChildByLocalName(spPr, 'noFill') ? undefined : fillRefColor);
            const ln = spPr ? getDirectChildByLocalName(spPr, 'ln') : undefined;
            const borderColor = ln && !getDirectChildByLocalName(ln, 'noFill')
              ? extractFillColor(ln, themeColors)
              : undefined;
            const prstGeom = spPr ? getDirectChildByLocalName(spPr, 'prstGeom') : undefined;
            const prst = prstGeom?.getAttribute('prst') || 'rect';
            const shapeGeom: 'rect' | 'roundRect' | 'ellipse' =
              prst === 'ellipse' ? 'ellipse' : prst.toLowerCase().includes('round') ? 'roundRect' : 'rect';

            // Parse text body with full OOXML font-size inheritance + bodyPr wrap/autofit + per-run styling
            const txBody = getDirectChildByLocalName(child, 'txBody');
            const paragraphs: PptParagraph[] = [];
            let vAlign: 'top' | 'middle' | 'bottom' = 'top';
            let wrapMode: 'square' | 'none' = 'square';
            let autofit: 'norm' | 'shape' | 'none' = 'none';
            let paddingPt = { t: 3.6, r: 7.2, b: 3.6, l: 7.2 };

            if (txBody) {
              const bodyPr = getDirectChildByLocalName(txBody, 'bodyPr');
              const anchor = bodyPr?.getAttribute('anchor');
              if (anchor === 'ctr') vAlign = 'middle';
              else if (anchor === 'b') vAlign = 'bottom';

              if (bodyPr?.getAttribute('wrap') === 'none') {
                wrapMode = 'none';
              }

              if (bodyPr) {
                const lIns = bodyPr.getAttribute('lIns');
                const rIns = bodyPr.getAttribute('rIns');
                const tIns = bodyPr.getAttribute('tIns');
                const bIns = bodyPr.getAttribute('bIns');
                paddingPt = {
                  l: lIns !== null ? Math.max(0, Number(lIns) / 12700) : 7.2,
                  r: rIns !== null ? Math.max(0, Number(rIns) / 12700) : 7.2,
                  t: tIns !== null ? Math.max(0, Number(tIns) / 12700) : 3.6,
                  b: bIns !== null ? Math.max(0, Number(bIns) / 12700) : 3.6,
                };
              }

              // PowerPoint autofit (<a:normAutofit fontScale="65000" lnSpcReduction="20000"/> | <a:spAutoFit/> | <a:noAutofit/>)
              const normAutofit = bodyPr ? getDirectChildByLocalName(bodyPr, 'normAutofit') : undefined;
              const spAutoFit = bodyPr ? getDirectChildByLocalName(bodyPr, 'spAutoFit') : undefined;
              if (normAutofit) autofit = 'norm';
              else if (spAutoFit) autofit = 'shape';

              const rawFontScale = Number(normAutofit?.getAttribute('fontScale') ?? 100000);
              const fontScale =
                Number.isFinite(rawFontScale) && rawFontScale > 0
                  ? Math.max(0.25, Math.min(1.5, rawFontScale / 100000))
                  : 1;
              const rawLnSpcRed = Number(normAutofit?.getAttribute('lnSpcReduction') ?? 0);
              const lnSpcReduction =
                Number.isFinite(rawLnSpcRed) && rawLnSpcRed > 0
                  ? Math.max(0, Math.min(0.45, rawLnSpcRed / 100000))
                  : 0;

              const shapeLstStyles = extractLevelStyleMap(
                getDirectChildByLocalName(txBody, 'lstStyle'),
                themeColors,
              );

              const masterBucket: LevelStyleMap =
                phType === 'ctrTitle' || phType === 'title'
                  ? masterTxStyles.title
                  : ph
                    ? masterTxStyles.body
                    : masterTxStyles.other;

              for (const p of getDirectChildrenByLocalName(txBody, 'p')) {
                const pPr = getDirectChildByLocalName(p, 'pPr');
                const lvl = Math.max(0, Math.min(8, Number(pPr?.getAttribute('lvl') ?? 0)));

                // Full OOXML cascade: fallback -> presentation default -> master txStyles -> master ph -> layout ph -> shape lstStyle -> pPr
                const resolved: Required<LevelStyle> = {
                  fontSizePt:
                    phType === 'ctrTitle' || phType === 'title'
                      ? 40
                      : phType === 'subTitle'
                        ? 22
                        : 18,
                  bold: phType === 'ctrTitle' || phType === 'title',
                  italic: false,
                  color: fontRefColor ?? themeColors.tx1 ?? '#0F172A',
                  align: phType === 'ctrTitle' ? 'center' : 'left',
                };

                applyLevelStyleMap(resolved, presDefaultStyles, lvl);
                applyLevelStyleMap(resolved, masterBucket, lvl);
                if (masterPh) {
                  applyLevelStyle(resolved, masterPh);
                  applyLevelStyleMap(resolved, masterPh.levelStyles, lvl);
                }
                if (layoutPh) {
                  applyLevelStyle(resolved, layoutPh);
                  applyLevelStyleMap(resolved, layoutPh.levelStyles, lvl);
                }
                applyLevelStyleMap(resolved, shapeLstStyles, lvl);
                applyLevelStyle(resolved, extractLevelStyleFromPPr(pPr, themeColors));

                // Line spacing & paragraph spacing (supports spcPct, spcPts, lnSpcReduction)
                let lineHeight = 1.15;
                const lnSpc = pPr ? getDirectChildByLocalName(pPr, 'lnSpc') : undefined;
                const spcPct = lnSpc ? getDirectChildByLocalName(lnSpc, 'spcPct') : undefined;
                const spcPts = lnSpc ? getDirectChildByLocalName(lnSpc, 'spcPts') : undefined;
                if (spcPct?.getAttribute('val')) {
                  const pct = Number(spcPct.getAttribute('val')) / 100000;
                  if (Number.isFinite(pct) && pct > 0.5) {
                    lineHeight = Math.max(0.95, Math.min(1.85, pct * 1.12));
                  }
                } else if (spcPts?.getAttribute('val')) {
                  const pts = Number(spcPts.getAttribute('val')) / 100;
                  if (Number.isFinite(pts) && pts > 4 && resolved.fontSizePt > 0) {
                    lineHeight = Math.max(0.95, Math.min(2.0, pts / resolved.fontSizePt));
                  }
                }
                if (lnSpcReduction > 0) {
                  lineHeight = Math.max(0.95, Math.round((lineHeight - lnSpcReduction) * 100) / 100);
                }

                const parseParaSpacePt = (tagName: string): number | undefined => {
                  const sp = pPr ? getDirectChildByLocalName(pPr, tagName) : undefined;
                  if (!sp) return undefined;
                  const ptsEl = getDirectChildByLocalName(sp, 'spcPts');
                  if (ptsEl?.getAttribute('val')) {
                    const v = Number(ptsEl.getAttribute('val')) / 100;
                    if (Number.isFinite(v) && v >= 0) return Math.min(40, v * fontScale);
                  }
                  const pctEl = getDirectChildByLocalName(sp, 'spcPct');
                  if (pctEl?.getAttribute('val')) {
                    const pct = Number(pctEl.getAttribute('val')) / 100000;
                    if (Number.isFinite(pct) && pct >= 0) {
                      return Math.min(36, Math.round(resolved.fontSizePt * fontScale * pct * 10) / 10);
                    }
                  }
                  return undefined;
                };
                const spaceBeforePt = parseParaSpacePt('spcBef');
                const spaceAfterPt = parseParaSpacePt('spcAft');

                const hasBullet =
                  Boolean(pPr && (getDirectChildByLocalName(pPr, 'buChar') || getDirectChildByLocalName(pPr, 'buAutoNum'))) &&
                  !Boolean(pPr && getDirectChildByLocalName(pPr, 'buNone'));

                const runs: PptRun[] = [];
                let lineText = '';

                for (const pChild of Array.from(p.children)) {
                  if (pChild.localName === 'r' || pChild.localName === 'fld') {
                    const rPr = getDirectChildByLocalName(pChild, 'rPr');
                    let rSize = resolved.fontSizePt;
                    let rBold = resolved.bold;
                    let rItalic = resolved.italic;
                    let rColor = resolved.color;

                    if (rPr) {
                      const sz = Number(rPr.getAttribute('sz') ?? 0);
                      if (sz > 0) rSize = sz / 100;
                      const bAttr = rPr.getAttribute('b');
                      if (bAttr === '1' || bAttr === 'true') rBold = true;
                      else if (bAttr === '0' || bAttr === 'false') rBold = false;
                      const iAttr = rPr.getAttribute('i');
                      if (iAttr === '1' || iAttr === 'true') rItalic = true;
                      else if (iAttr === '0' || iAttr === 'false') rItalic = false;
                      const c = resolveColorFromContainer(rPr, themeColors);
                      if (c) rColor = c;
                    }

                    const scaledSize = Math.round(rSize * fontScale * 10) / 10;
                    const tEl = getDirectChildByLocalName(pChild, 't');
                    const runText = tEl?.textContent ?? '';
                    lineText += runText;
                    if (runText.length > 0) {
                      runs.push({
                        text: runText,
                        fontSizePt: scaledSize,
                        bold: rBold,
                        italic: rItalic,
                        color: rColor,
                      });
                    }
                  } else if (pChild.localName === 'br') {
                    lineText += '\n';
                    runs.push({
                      text: '\n',
                      fontSizePt: Math.round(resolved.fontSizePt * fontScale * 10) / 10,
                      bold: resolved.bold,
                      italic: resolved.italic,
                      color: resolved.color,
                    });
                  }
                }

                const primaryRun = runs.find((r) => r.text.trim().length > 0) || runs[0];
                const fallbackScaledPt = Math.round(resolved.fontSizePt * fontScale * 10) / 10;

                paragraphs.push({
                  text: lineText,
                  runs,
                  align: resolved.align,
                  fontSizePt: primaryRun?.fontSizePt ?? fallbackScaledPt,
                  bold: primaryRun?.bold ?? resolved.bold,
                  italic: primaryRun?.italic ?? resolved.italic,
                  color: primaryRun?.color ?? resolved.color,
                  lineHeight,
                  spaceBeforePt,
                  spaceAfterPt,
                  bullet: hasBullet && lineText.trim().length > 0,
                });
              }
            }

            const fullText = paragraphs.map((p) => p.text).join('\n');
            const hasText = fullText.trim().length > 0;

            // Skip completely empty, invisible shapes
            if (!hasText && !fillColor && !borderColor) continue;

            // If still no geometry box (rare custom layout), infer non-overlapping placeholder zone
            if (!box) {
              if (!hasText) continue;
              if (phType === 'ctrTitle' || phType === 'title') {
                box = { x: slideWidthEmu * 0.06, y: slideHeightEmu * 0.06, cx: slideWidthEmu * 0.88, cy: slideHeightEmu * 0.16, rot: 0 };
              } else if (phType === 'subTitle') {
                box = { x: slideWidthEmu * 0.1, y: slideHeightEmu * 0.42, cx: slideWidthEmu * 0.8, cy: slideHeightEmu * 0.16, rot: 0 };
              } else if (phType === 'ftr' || phType === 'dt' || phType === 'sldNum') {
                box = { x: slideWidthEmu * 0.06, y: slideHeightEmu * 0.9, cx: slideWidthEmu * 0.88, cy: slideHeightEmu * 0.06, rot: 0 };
              } else {
                box = { x: slideWidthEmu * 0.06, y: slideHeightEmu * 0.24, cx: slideWidthEmu * 0.88, cy: slideHeightEmu * 0.66, rot: 0 };
              }
            }

            const firstNonEmpty = paragraphs.find((p) => p.text.trim().length > 0) || paragraphs[0];
            seq++;
            elements.push({
              kind: 'text',
              id: `${fromMaster ? 'm' : 's'}-txt-${slideIdx}-${spId}-${seq}`,
              originalSpId: fromMaster ? undefined : spId,
              text: fullText,
              paragraphs,
              x: (box.x / slideWidthEmu) * 100,
              y: (box.y / slideHeightEmu) * 100,
              w: Math.max(1, (box.cx / slideWidthEmu) * 100),
              h: Math.max(1, (box.cy / slideHeightEmu) * 100),
              rotation: box.rot,
              fontSize: Math.round(firstNonEmpty?.fontSizePt ?? 16),
              bold: firstNonEmpty?.bold ?? false,
              color: firstNonEmpty?.color ?? '#0F172A',
              align: firstNonEmpty?.align ?? 'left',
              vAlign,
              wrapMode,
              autofit,
              paddingPt,
              fillColor,
              borderColor,
              shapeGeom,
              hasText,
              fromMaster,
            });
            continue;
          }

          if (child.localName === 'pic') {
            const cNvPr = getElementsByLocalName(child, 'cNvPr')[0];
            const spId = cNvPr?.getAttribute('id') || `pic-${slideIdx}-${seq}`;
            const blip = getElementsByLocalName(child, 'blip')[0];
            const embedId = blip?.getAttributeNS(NS_R, 'embed') || blip?.getAttribute('r:embed');
            if (!embedId || !rels.has(embedId)) continue;
            const mediaPath = rels.get(embedId)!.target;
            const src = await loadMediaDataUrl(mediaPath);
            if (!src) continue;

            const box = extractBoxEmu(getDirectChildByLocalName(child, 'spPr'), tf);
            if (!box) continue;
            seq++;
            elements.push({
              kind: 'image',
              id: `${fromMaster ? 'm' : 's'}-img-${slideIdx}-${spId}-${seq}`,
              originalSpId: fromMaster ? undefined : spId,
              originalRelId: embedId,
              originalMediaPath: mediaPath,
              src,
              x: (box.x / slideWidthEmu) * 100,
              y: (box.y / slideHeightEmu) * 100,
              w: Math.max(2, (box.cx / slideWidthEmu) * 100),
              h: Math.max(2, (box.cy / slideHeightEmu) * 100),
              rotation: box.rot,
              fromMaster,
            });
            continue;
          }

          if (child.localName === 'graphicFrame' && !fromMaster) {
            const tbl = getElementsByLocalName(child, 'tbl')[0];
            if (!tbl) continue;
            const cNvPr = getElementsByLocalName(child, 'cNvPr')[0];
            const spId = cNvPr?.getAttribute('id') || `tbl-${slideIdx}-${seq}`;
            const xfrm = getDirectChildByLocalName(child, 'xfrm');
            const off = xfrm ? getDirectChildByLocalName(xfrm, 'off') : undefined;
            const ext = xfrm ? getDirectChildByLocalName(xfrm, 'ext') : undefined;
            if (!off || !ext) continue;
            const box: BoxEmu = {
              x: tf.offX + Number(off.getAttribute('x') ?? 0) * tf.scaleX,
              y: tf.offY + Number(off.getAttribute('y') ?? 0) * tf.scaleY,
              cx: Number(ext.getAttribute('cx') ?? 0) * tf.scaleX,
              cy: Number(ext.getAttribute('cy') ?? 0) * tf.scaleY,
              rot: 0,
            };
            if (box.cx <= 0 || box.cy <= 0) continue;

            // Parse <a:tblGrid>/<a:gridCol> for exact PowerPoint table column widths
            const tblGrid = getDirectChildByLocalName(tbl, 'tblGrid');
            const gridCols = tblGrid
              ? getDirectChildrenByLocalName(tblGrid, 'gridCol').map((gc) => Number(gc.getAttribute('w') ?? 0))
              : [];
            const totalGridW = gridCols.reduce((sum, w) => sum + (w > 0 ? w : 0), 0);
            const colWidthPcts =
              totalGridW > 0
                ? gridCols.map((w) => Math.max(3, Math.round((w / totalGridW) * 1000) / 10))
                : undefined;

            const rows: PptTableCell[][] = [];
            for (const tr of getDirectChildrenByLocalName(tbl, 'tr')) {
              const rowCells: PptTableCell[] = [];
              for (const tc of getDirectChildrenByLocalName(tr, 'tc')) {
                const hMerge = tc.getAttribute('hMerge') === '1' || tc.getAttribute('hMerge') === 'true';
                const vMerge = tc.getAttribute('vMerge') === '1' || tc.getAttribute('vMerge') === 'true';
                const colSpan = Math.max(1, Number(tc.getAttribute('gridSpan') ?? 1));
                const rowSpan = Math.max(1, Number(tc.getAttribute('rowSpan') ?? 1));
                const tcPr = getDirectChildByLocalName(tc, 'tcPr');
                const cellFill = extractFillColor(tcPr, themeColors);
                const tEls = getElementsByLocalName(tc, 't');
                const cellText = tEls.map((t) => t.textContent ?? '').join('');
                const firstRPr = getElementsByLocalName(tc, 'rPr')[0];
                const sz = Number(firstRPr?.getAttribute('sz') ?? 0);
                const fontSizePt = sz > 0 ? Math.round((sz / 100) * 10) / 10 : 12;
                const bold = firstRPr?.getAttribute('b') === '1';
                const color = resolveColorFromContainer(firstRPr, themeColors) || '#0F172A';
                rowCells.push({
                  text: cellText,
                  fillColor: cellFill,
                  color,
                  bold,
                  fontSizePt,
                  colSpan,
                  rowSpan,
                  skip: hMerge || vMerge,
                });
              }
              if (rowCells.length > 0) rows.push(rowCells);
            }
            if (rows.length > 0) {
              seq++;
              elements.push({
                kind: 'table',
                id: `s-tbl-${slideIdx}-${spId}-${seq}`,
                originalSpId: spId,
                x: (box.x / slideWidthEmu) * 100,
                y: (box.y / slideHeightEmu) * 100,
                w: Math.max(5, (box.cx / slideWidthEmu) * 100),
                h: Math.max(5, (box.cy / slideHeightEmu) * 100),
                colWidthPcts,
                rows,
              });
            }
          }
        }
      };

      await visitContainer(spTree, IDENTITY_TRANSFORM);
      return elements;
    };

    const slides: PptSlideModel[] = [];

    for (let idx = 0; idx < slidePaths.length; idx++) {
      const slidePath = slidePaths[idx];
      const slideXmlStr = await zip.file(slidePath)?.async('string');
      if (!slideXmlStr) continue;
      const slideDoc = parseXml(slideXmlStr);
      const slideRels = await readRelsMap(zip, slidePath);

      // Resolve linked slideLayout & slideMaster
      const layoutRel = Array.from(slideRels.values()).find((r) => r.type.includes('slideLayout'));
      const layoutPath = layoutRel?.target;
      const layoutStr = layoutPath ? await zip.file(layoutPath)?.async('string') : undefined;
      const layoutDoc = layoutStr ? parseXml(layoutStr) : null;
      const layoutRels = layoutPath ? await readRelsMap(zip, layoutPath) : new Map();

      const masterRel = Array.from(layoutRels.values()).find((r) => r.type.includes('slideMaster'));
      const masterPath = masterRel?.target;
      const masterStr = masterPath ? await zip.file(masterPath)?.async('string') : undefined;
      const masterDoc = masterStr ? parseXml(masterStr) : null;
      const masterRels = masterPath ? await readRelsMap(zip, masterPath) : new Map();

      const layoutPhMap = extractPlaceholderMap(layoutDoc, themeColors);
      const masterPhMap = extractPlaceholderMap(masterDoc, themeColors);
      const masterTxStyles = parseMasterTxStyles(masterDoc, themeColors);

      // Background fallback chain: slide -> layout -> master -> theme bg1 -> #FFFFFF
      const bgSlide = await extractBackground(slideDoc, slideRels);
      const bgLayout = !bgSlide.color && !bgSlide.image ? await extractBackground(layoutDoc, layoutRels) : {};
      const bgMaster =
        !bgSlide.color && !bgSlide.image && !bgLayout.color && !bgLayout.image
          ? await extractBackground(masterDoc, masterRels)
          : {};

      const background = bgSlide.color || bgLayout.color || bgMaster.color || themeColors.bg1 || '#FFFFFF';
      const backgroundImage = bgSlide.image || bgLayout.image || bgMaster.image;

      // Non-placeholder decorative elements from master & layout (logos, header bars, footer lines)
      const masterElems = masterDoc
        ? await parseSpTreeElements(masterDoc, masterRels, idx, new Map(), new Map(), masterTxStyles, true)
        : [];
      const layoutElems = layoutDoc
        ? await parseSpTreeElements(layoutDoc, layoutRels, idx, new Map(), new Map(), masterTxStyles, true)
        : [];

      // Actual editable slide elements in exact Z-order
      const slideElems = await parseSpTreeElements(
        slideDoc,
        slideRels,
        idx,
        layoutPhMap,
        masterPhMap,
        masterTxStyles,
        false,
      );

      slides.push({
        id: `slide-${idx + 1}`,
        originalSlidePath: slidePath,
        background,
        backgroundImage,
        masterElements: [...masterElems, ...layoutElems],
        elements: slideElems,
        deletedSpIds: [],
      });
    }

    const session = new PptxSession(zip, slideWidthEmu, slideHeightEmu);
    return {
      session,
      deck: {
        slideWidthEmu,
        slideHeightEmu,
        slideWidthPt: slideWidthEmu / 12700,
        slideHeightPt: slideHeightEmu / 12700,
        aspectRatio: slideWidthEmu / slideHeightEmu,
        slides,
      },
    };
  }

  private buildTextParagraphs(doc: Document, el: PptTextElement): Element[] {
    const lines = el.text.split('\n');
    const hex = cleanHex(el.color);
    const sz = String(Math.max(8, Math.round(el.fontSize)) * 100);
    const algn = mapAlignToPpt(el.align);

    return lines.map((line) => {
      const p = doc.createElementNS(NS_A, 'a:p');
      const pPr = doc.createElementNS(NS_A, 'a:pPr');
      pPr.setAttribute('algn', algn);
      p.appendChild(pPr);

      const r = doc.createElementNS(NS_A, 'a:r');
      const rPr = doc.createElementNS(NS_A, 'a:rPr');
      rPr.setAttribute('lang', 'ko-KR');
      rPr.setAttribute('sz', sz);
      if (el.bold) rPr.setAttribute('b', '1');
      const solidFill = doc.createElementNS(NS_A, 'a:solidFill');
      const srgbClr = doc.createElementNS(NS_A, 'a:srgbClr');
      srgbClr.setAttribute('val', hex);
      solidFill.appendChild(srgbClr);
      rPr.appendChild(solidFill);
      r.appendChild(rPr);

      const t = doc.createElementNS(NS_A, 'a:t');
      t.textContent = line;
      r.appendChild(t);
      p.appendChild(r);
      return p;
    });
  }

  private createSpElement(doc: Document, spId: number, el: PptTextElement): Element {
    const x = Math.round((el.x / 100) * this.slideWidthEmu);
    const y = Math.round((el.y / 100) * this.slideHeightEmu);
    const cx = Math.round((el.w / 100) * this.slideWidthEmu);
    const cy = Math.round((el.h / 100) * this.slideHeightEmu);

    const sp = doc.createElementNS(NS_P, 'p:sp');
    const nvSpPr = doc.createElementNS(NS_P, 'p:nvSpPr');
    const cNvPr = doc.createElementNS(NS_P, 'p:cNvPr');
    cNvPr.setAttribute('id', String(spId));
    cNvPr.setAttribute('name', `TextBox ${spId}`);
    const cNvSpPr = doc.createElementNS(NS_P, 'p:cNvSpPr');
    cNvSpPr.setAttribute('txBox', '1');
    nvSpPr.append(cNvPr, cNvSpPr, doc.createElementNS(NS_P, 'p:nvPr'));

    const spPr = doc.createElementNS(NS_P, 'p:spPr');
    const xfrm = doc.createElementNS(NS_A, 'a:xfrm');
    const off = doc.createElementNS(NS_A, 'a:off');
    off.setAttribute('x', String(x));
    off.setAttribute('y', String(y));
    const ext = doc.createElementNS(NS_A, 'a:ext');
    ext.setAttribute('cx', String(cx));
    ext.setAttribute('cy', String(cy));
    xfrm.append(off, ext);
    const prstGeom = doc.createElementNS(NS_A, 'a:prstGeom');
    prstGeom.setAttribute('prst', el.shapeGeom === 'roundRect' ? 'roundRect' : 'rect');
    prstGeom.appendChild(doc.createElementNS(NS_A, 'a:avLst'));
    spPr.append(xfrm, prstGeom);

    if (el.fillColor) {
      const sf = doc.createElementNS(NS_A, 'a:solidFill');
      const clr = doc.createElementNS(NS_A, 'a:srgbClr');
      clr.setAttribute('val', cleanHex(el.fillColor));
      sf.appendChild(clr);
      spPr.appendChild(sf);
    } else {
      spPr.appendChild(doc.createElementNS(NS_A, 'a:noFill'));
    }

    const txBody = doc.createElementNS(NS_P, 'p:txBody');
    const bodyPr = doc.createElementNS(NS_A, 'a:bodyPr');
    bodyPr.setAttribute('wrap', 'square');
    txBody.append(bodyPr, doc.createElementNS(NS_A, 'a:lstStyle'));
    for (const p of this.buildTextParagraphs(doc, el)) {
      txBody.appendChild(p);
    }

    sp.append(nvSpPr, spPr, txBody);
    return sp;
  }

  private createPicElement(doc: Document, spId: number, rId: string, img: PptImageElement): Element {
    const x = Math.round((img.x / 100) * this.slideWidthEmu);
    const y = Math.round((img.y / 100) * this.slideHeightEmu);
    const cx = Math.round((img.w / 100) * this.slideWidthEmu);
    const cy = Math.round((img.h / 100) * this.slideHeightEmu);

    const pic = doc.createElementNS(NS_P, 'p:pic');
    const nvPicPr = doc.createElementNS(NS_P, 'p:nvPicPr');
    const cNvPr = doc.createElementNS(NS_P, 'p:cNvPr');
    cNvPr.setAttribute('id', String(spId));
    cNvPr.setAttribute('name', `Picture ${spId}`);
    nvPicPr.append(cNvPr, doc.createElementNS(NS_P, 'p:cNvPicPr'), doc.createElementNS(NS_P, 'p:nvPr'));

    const blipFill = doc.createElementNS(NS_P, 'p:blipFill');
    const blip = doc.createElementNS(NS_A, 'a:blip');
    blip.setAttributeNS(NS_R, 'r:embed', rId);
    const stretch = doc.createElementNS(NS_A, 'a:stretch');
    stretch.appendChild(doc.createElementNS(NS_A, 'a:fillRect'));
    blipFill.append(blip, stretch);

    const spPr = doc.createElementNS(NS_P, 'p:spPr');
    const xfrm = doc.createElementNS(NS_A, 'a:xfrm');
    const off = doc.createElementNS(NS_A, 'a:off');
    off.setAttribute('x', String(x));
    off.setAttribute('y', String(y));
    const ext = doc.createElementNS(NS_A, 'a:ext');
    ext.setAttribute('cx', String(cx));
    ext.setAttribute('cy', String(cy));
    xfrm.append(off, ext);
    const prstGeom = doc.createElementNS(NS_A, 'a:prstGeom');
    prstGeom.setAttribute('prst', 'rect');
    prstGeom.appendChild(doc.createElementNS(NS_A, 'a:avLst'));
    spPr.append(xfrm, prstGeom);

    pic.append(nvPicPr, blipFill, spPr);
    return pic;
  }

  private findElementBySpId(root: Element, localNames: string[], spId: string): Element | null {
    for (const el of getElementsByLocalName(root, localNames[0]).concat(
      localNames.slice(1).flatMap((n) => getElementsByLocalName(root, n)),
    )) {
      const nv =
        getDirectChildByLocalName(el, 'nvSpPr') ||
        getDirectChildByLocalName(el, 'nvPicPr') ||
        getDirectChildByLocalName(el, 'nvGraphicFramePr');
      const cNvPr = nv ? getDirectChildByLocalName(nv, 'cNvPr') : undefined;
      if (cNvPr?.getAttribute('id') === spId) return el;
    }
    return null;
  }

  async exportBytes(slides: PptSlideModel[]): Promise<Uint8Array> {
    const clonedBuf = await this.zip.generateAsync({ type: 'uint8array' });
    const outZip = await JSZip.loadAsync(clonedBuf);

    const ctStr = await outZip.file('[Content_Types].xml')?.async('string');
    const ctDoc = ctStr ? parseXml(ctStr) : null;

    const presStr = await outZip.file('ppt/presentation.xml')?.async('string');
    const presRelsStr = await outZip.file('ppt/_rels/presentation.xml.rels')?.async('string');
    const presDoc = presStr ? parseXml(presStr) : null;
    const presRelsDoc = presRelsStr ? parseXml(presRelsStr) : null;

    let maxSlideNum = 0;
    let maxMediaNum = 0;
    for (const filePath of Object.keys(outZip.files)) {
      const sm = filePath.match(/^ppt\/slides\/slide(\d+)\.xml$/i);
      if (sm) maxSlideNum = Math.max(maxSlideNum, Number(sm[1]));
      const mm = filePath.match(/^ppt\/media\/image(\d+)\./i);
      if (mm) maxMediaNum = Math.max(maxMediaNum, Number(mm[1]));
    }

    const targetToPresRId = new Map<string, string>();
    let maxPresRId = 1;
    if (presRelsDoc) {
      for (const rel of getElementsByLocalName(presRelsDoc, 'Relationship')) {
        const id = rel.getAttribute('Id') || '';
        const target = rel.getAttribute('Target') || '';
        const m = id.match(/rId(\d+)/);
        if (m) maxPresRId = Math.max(maxPresRId, Number(m[1]));
        targetToPresRId.set(resolveRelativePath('ppt', target), id);
      }
    }

    const ensureContentTypeExt = (ext: string, mime: string) => {
      if (!ctDoc) return;
      const defaults = getElementsByLocalName(ctDoc, 'Default');
      if (!defaults.some((d) => d.getAttribute('Extension')?.toLowerCase() === ext.toLowerCase())) {
        const el = ctDoc.createElementNS(NS_CT, 'Default');
        el.setAttribute('Extension', ext);
        el.setAttribute('ContentType', mime);
        ctDoc.documentElement.appendChild(el);
      }
    };

    const ensureSlideOverride = (partName: string) => {
      if (!ctDoc) return;
      const overrides = getElementsByLocalName(ctDoc, 'Override');
      if (!overrides.some((o) => o.getAttribute('PartName') === partName)) {
        const el = ctDoc.createElementNS(NS_CT, 'Override');
        el.setAttribute('PartName', partName);
        el.setAttribute(
          'ContentType',
          'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
        );
        ctDoc.documentElement.appendChild(el);
      }
    };

    let defaultLayoutTarget = '../slideLayouts/slideLayout1.xml';
    for (const f of Object.keys(outZip.files)) {
      if (/^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/i.test(f)) {
        const s = await outZip.file(f)?.async('string');
        if (s) {
          const d = parseXml(s);
          const layoutRel = getElementsByLocalName(d, 'Relationship').find((r) =>
            (r.getAttribute('Type') || '').includes('slideLayout'),
          );
          if (layoutRel?.getAttribute('Target')) {
            defaultLayoutTarget = layoutRel.getAttribute('Target')!;
            break;
          }
        }
      }
    }

    const orderedPresRIds: string[] = [];

    for (const slide of slides) {
      let slidePath = slide.originalSlidePath;
      let isNewSlide = false;

      if (!slidePath || !outZip.file(slidePath)) {
        isNewSlide = true;
        maxSlideNum += 1;
        slidePath = `ppt/slides/slide${maxSlideNum}.xml`;

        if (slide.sourceSlidePath && outZip.file(slide.sourceSlidePath)) {
          const srcXml = await outZip.file(slide.sourceSlidePath)!.async('string');
          outZip.file(slidePath, srcXml);
          const srcFileName = slide.sourceSlidePath.split('/').pop()!;
          const srcRels = outZip.file(`ppt/slides/_rels/${srcFileName}.rels`);
          if (srcRels) {
            outZip.file(`ppt/slides/_rels/slide${maxSlideNum}.xml.rels`, await srcRels.async('string'));
          }
        } else {
          outZip.file(slidePath, BLANK_SLIDE_XML);
          const blankRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_REL}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="${defaultLayoutTarget}"/>
</Relationships>`;
          outZip.file(`ppt/slides/_rels/slide${maxSlideNum}.xml.rels`, blankRels);
        }

        ensureSlideOverride(`/${slidePath}`);
        if (presRelsDoc) {
          maxPresRId += 1;
          const newRId = `rId${maxPresRId}`;
          const relEl = presRelsDoc.createElementNS(NS_REL, 'Relationship');
          relEl.setAttribute('Id', newRId);
          relEl.setAttribute(
            'Type',
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide',
          );
          relEl.setAttribute('Target', `slides/slide${maxSlideNum}.xml`);
          presRelsDoc.documentElement.appendChild(relEl);
          targetToPresRId.set(slidePath, newRId);
        }
      }

      const presRId = targetToPresRId.get(slidePath);
      if (presRId) orderedPresRIds.push(presRId);

      const slideXmlStr = await outZip.file(slidePath)!.async('string');
      const slideDoc = parseXml(slideXmlStr);
      const cSld = getElementsByLocalName(slideDoc, 'cSld')[0];
      const spTree = getElementsByLocalName(slideDoc, 'spTree')[0];
      if (!spTree || !cSld) continue;

      if (slide.backgroundModified || isNewSlide) {
        const existingBg = getDirectChildByLocalName(cSld, 'bg');
        if (existingBg) cSld.removeChild(existingBg);
        const bg = slideDoc.createElementNS(NS_P, 'p:bg');
        const bgPr = slideDoc.createElementNS(NS_P, 'p:bgPr');
        const solidFill = slideDoc.createElementNS(NS_A, 'a:solidFill');
        const srgbClr = slideDoc.createElementNS(NS_A, 'a:srgbClr');
        srgbClr.setAttribute('val', cleanHex(slide.background));
        solidFill.appendChild(srgbClr);
        bgPr.append(solidFill, slideDoc.createElementNS(NS_A, 'a:effectLst'));
        bg.appendChild(bgPr);
        cSld.insertBefore(bg, spTree);
      }

      let maxSpId = 10;
      for (const cNvPr of getElementsByLocalName(spTree, 'cNvPr')) {
        const num = Number(cNvPr.getAttribute('id') ?? 0);
        if (num > maxSpId) maxSpId = num;
      }

      // Delete removed shapes/images/tables anywhere in spTree (including nested grpSp)
      for (const delId of slide.deletedSpIds) {
        const targetEl = this.findElementBySpId(spTree, ['sp', 'pic', 'graphicFrame'], delId);
        if (targetEl?.parentNode) {
          targetEl.parentNode.removeChild(targetEl);
        }
      }

      // Load slide rels lazily if we need to add/replace images
      const slideFileName = slidePath.split('/').pop()!;
      const relsPath = `ppt/slides/_rels/${slideFileName}.rels`;
      let relsDoc: Document | null = null;
      let maxSlideRId = 1;
      const ensureRelsDoc = async () => {
        if (relsDoc) return relsDoc;
        const rStr =
          (await outZip.file(relsPath)?.async('string')) ||
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_REL}"/>`;
        relsDoc = parseXml(rStr);
        for (const r of getElementsByLocalName(relsDoc, 'Relationship')) {
          const m = (r.getAttribute('Id') || '').match(/rId(\d+)/);
          if (m) maxSlideRId = Math.max(maxSlideRId, Number(m[1]));
        }
        return relsDoc;
      };

      for (const el of slide.elements) {
        if (el.kind === 'text') {
          if (el.isNew || !el.originalSpId) {
            maxSpId += 1;
            spTree.appendChild(this.createSpElement(slideDoc, maxSpId, el));
          } else if (el.modified || el.geomModified) {
            const spEl = this.findElementBySpId(spTree, ['sp'], el.originalSpId);
            if (!spEl) continue;

            if (el.geomModified) {
              const spPr = getDirectChildByLocalName(spEl, 'spPr');
              const xfrm = spPr ? getDirectChildByLocalName(spPr, 'xfrm') : undefined;
              if (xfrm) {
                const off = getDirectChildByLocalName(xfrm, 'off');
                const ext = getDirectChildByLocalName(xfrm, 'ext');
                if (off && ext) {
                  off.setAttribute('x', String(Math.round((el.x / 100) * this.slideWidthEmu)));
                  off.setAttribute('y', String(Math.round((el.y / 100) * this.slideHeightEmu)));
                  ext.setAttribute('cx', String(Math.round((el.w / 100) * this.slideWidthEmu)));
                  ext.setAttribute('cy', String(Math.round((el.h / 100) * this.slideHeightEmu)));
                }
              }
            }

            if (el.modified) {
              let txBody = getDirectChildByLocalName(spEl, 'txBody');
              if (!txBody) {
                txBody = slideDoc.createElementNS(NS_P, 'p:txBody');
                txBody.append(
                  slideDoc.createElementNS(NS_A, 'a:bodyPr'),
                  slideDoc.createElementNS(NS_A, 'a:lstStyle'),
                );
                spEl.appendChild(txBody);
              }
              for (const p of getDirectChildrenByLocalName(txBody, 'p')) {
                txBody.removeChild(p);
              }
              for (const p of this.buildTextParagraphs(slideDoc, el)) {
                txBody.appendChild(p);
              }
            }
          }
        } else if (el.kind === 'image') {
          if (el.isNew || !el.originalSpId) {
            const parsed = parseDataUrl(el.src);
            if (!parsed) continue;
            const rDoc = await ensureRelsDoc();
            maxMediaNum += 1;
            const mediaFileName = `image${maxMediaNum}.${parsed.ext}`;
            outZip.file(`ppt/media/${mediaFileName}`, parsed.bytes);
            ensureContentTypeExt(parsed.ext, parsed.mime);

            maxSlideRId += 1;
            const imgRId = `rId${maxSlideRId}`;
            const relEl = rDoc.createElementNS(NS_REL, 'Relationship');
            relEl.setAttribute('Id', imgRId);
            relEl.setAttribute(
              'Type',
              'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
            );
            relEl.setAttribute('Target', `../media/${mediaFileName}`);
            rDoc.documentElement.appendChild(relEl);

            maxSpId += 1;
            spTree.appendChild(this.createPicElement(slideDoc, maxSpId, imgRId, el));
          } else {
            const picEl = this.findElementBySpId(spTree, ['pic'], el.originalSpId);
            if (!picEl) continue;

            if (el.geomModified) {
              const spPr = getDirectChildByLocalName(picEl, 'spPr');
              const xfrm = spPr ? getDirectChildByLocalName(spPr, 'xfrm') : undefined;
              if (xfrm) {
                const off = getDirectChildByLocalName(xfrm, 'off');
                const ext = getDirectChildByLocalName(xfrm, 'ext');
                if (off && ext) {
                  off.setAttribute('x', String(Math.round((el.x / 100) * this.slideWidthEmu)));
                  off.setAttribute('y', String(Math.round((el.y / 100) * this.slideHeightEmu)));
                  ext.setAttribute('cx', String(Math.round((el.w / 100) * this.slideWidthEmu)));
                  ext.setAttribute('cy', String(Math.round((el.h / 100) * this.slideHeightEmu)));
                }
              }
            }

            if (el.imageReplaced) {
              const parsed = parseDataUrl(el.src);
              if (parsed) {
                const rDoc = await ensureRelsDoc();
                maxMediaNum += 1;
                const mediaFileName = `image${maxMediaNum}.${parsed.ext}`;
                outZip.file(`ppt/media/${mediaFileName}`, parsed.bytes);
                ensureContentTypeExt(parsed.ext, parsed.mime);

                maxSlideRId += 1;
                const newRId = `rId${maxSlideRId}`;
                const relEl = rDoc.createElementNS(NS_REL, 'Relationship');
                relEl.setAttribute('Id', newRId);
                relEl.setAttribute(
                  'Type',
                  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
                );
                relEl.setAttribute('Target', `../media/${mediaFileName}`);
                rDoc.documentElement.appendChild(relEl);

                const blip = getElementsByLocalName(picEl, 'blip')[0];
                if (blip) {
                  blip.setAttributeNS(NS_R, 'r:embed', newRId);
                }
              }
            }
          }
        } else if (el.kind === 'table' && el.modified && el.originalSpId) {
          const gf = this.findElementBySpId(spTree, ['graphicFrame'], el.originalSpId);
          const tbl = gf ? getElementsByLocalName(gf, 'tbl')[0] : undefined;
          if (tbl) {
            const trs = getDirectChildrenByLocalName(tbl, 'tr');
            el.rows.forEach((rowData, rIdx) => {
              const tr = trs[rIdx];
              if (!tr) return;
              const tcs = getDirectChildrenByLocalName(tr, 'tc');
              rowData.forEach((cellData, cIdx) => {
                const tc = tcs[cIdx];
                if (!tc) return;
                const txBody = getDirectChildByLocalName(tc, 'txBody');
                if (!txBody) return;
                const existingT = getElementsByLocalName(txBody, 't')[0];
                if (existingT) {
                  existingT.textContent = cellData.text;
                  const rest = getElementsByLocalName(txBody, 't').slice(1);
                  rest.forEach((t) => (t.textContent = ''));
                } else {
                  const p = slideDoc.createElementNS(NS_A, 'a:p');
                  const r = slideDoc.createElementNS(NS_A, 'a:r');
                  const t = slideDoc.createElementNS(NS_A, 'a:t');
                  t.textContent = cellData.text;
                  r.appendChild(t);
                  p.appendChild(r);
                  txBody.appendChild(p);
                }
              });
            });
          }
        }
      }

      if (relsDoc) {
        outZip.file(relsPath, serializeXml(relsDoc));
      }
      outZip.file(slidePath, serializeXml(slideDoc));
    }

    if (presDoc && orderedPresRIds.length > 0) {
      let sldIdLst = getElementsByLocalName(presDoc, 'sldIdLst')[0];
      if (!sldIdLst) {
        sldIdLst = presDoc.createElementNS(NS_P, 'p:sldIdLst');
        presDoc.documentElement.appendChild(sldIdLst);
      }
      while (sldIdLst.firstChild) sldIdLst.removeChild(sldIdLst.firstChild);

      let nextNumericId = 256;
      for (const rId of orderedPresRIds) {
        const sldId = presDoc.createElementNS(NS_P, 'p:sldId');
        sldId.setAttribute('id', String(nextNumericId++));
        sldId.setAttributeNS(NS_R, 'r:id', rId);
        sldIdLst.appendChild(sldId);
      }
      outZip.file('ppt/presentation.xml', serializeXml(presDoc));
    }

    if (presRelsDoc) {
      outZip.file('ppt/_rels/presentation.xml.rels', serializeXml(presRelsDoc));
    }
    if (ctDoc) {
      outZip.file('[Content_Types].xml', serializeXml(ctDoc));
    }

    return outZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }
}
