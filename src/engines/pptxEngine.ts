import JSZip from 'jszip';

export interface PptTextElement {
  id: string;
  originalSpId?: string;
  text: string;
  /** Percentage of slide width/height (0..100) */
  x: number;
  y: number;
  w: number;
  h: number;
  fontSize: number; // pt
  bold: boolean;
  color: string; // #RRGGBB
  align: 'left' | 'center' | 'right';
  modified?: boolean;
  isNew?: boolean;
}

export interface PptImageElement {
  id: string;
  src: string; // data URL
  x: number;
  y: number;
  w: number;
  h: number;
  isNew?: boolean;
}

export interface PptSlideModel {
  id: string;
  originalSlidePath?: string;
  sourceSlidePath?: string; // for duplicated slides
  background: string; // #RRGGBB
  backgroundModified?: boolean;
  texts: PptTextElement[];
  images: PptImageElement[];
  deletedSpIds: string[];
}

export interface PptDeckData {
  slideWidthEmu: number;
  slideHeightEmu: number;
  aspectRatio: number;
  slides: PptSlideModel[];
}

const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';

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

    let slideWidthEmu = 9144000; // 10 inches (16:9 default)
    let slideHeightEmu = 5143500; // 5.625 inches
    const slidePaths: string[] = [];

    const presXmlStr = await zip.file('ppt/presentation.xml')?.async('string');
    const presRelsStr = await zip.file('ppt/_rels/presentation.xml.rels')?.async('string');

    if (presXmlStr) {
      const presDoc = parseXml(presXmlStr);
      const sldSz = getElementsByLocalName(presDoc, 'sldSz')[0];
      if (sldSz) {
        const cx = Number(sldSz.getAttribute('cx'));
        const cy = Number(sldSz.getAttribute('cy'));
        if (cx > 0 && cy > 0) {
          slideWidthEmu = cx;
          slideHeightEmu = cy;
        }
      }

      if (presRelsStr) {
        const relsDoc = parseXml(presRelsStr);
        const relMap = new Map<string, string>();
        for (const rel of getElementsByLocalName(relsDoc, 'Relationship')) {
          const id = rel.getAttribute('Id');
          const target = rel.getAttribute('Target');
          if (id && target) relMap.set(id, resolveRelativePath('ppt', target));
        }

        for (const sldId of getElementsByLocalName(presDoc, 'sldId')) {
          const rId =
            sldId.getAttributeNS(NS_R, 'id') ||
            sldId.getAttribute('r:id') ||
            sldId.getAttribute('id');
          if (rId && relMap.has(rId)) {
            slidePaths.push(relMap.get(rId)!);
          }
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

    const slides: PptSlideModel[] = [];

    for (let idx = 0; idx < slidePaths.length; idx++) {
      const slidePath = slidePaths[idx];
      const slideXmlStr = await zip.file(slidePath)?.async('string');
      if (!slideXmlStr) continue;
      const slideDoc = parseXml(slideXmlStr);

      // Load slide rels for embedded images
      const slideFileName = slidePath.split('/').pop()!;
      const relsPath = `ppt/slides/_rels/${slideFileName}.rels`;
      const relsStr = await zip.file(relsPath)?.async('string');
      const slideRelMap = new Map<string, string>();
      if (relsStr) {
        const relsDoc = parseXml(relsStr);
        for (const rel of getElementsByLocalName(relsDoc, 'Relationship')) {
          const id = rel.getAttribute('Id');
          const target = rel.getAttribute('Target');
          if (id && target) {
            slideRelMap.set(id, resolveRelativePath('ppt/slides', target));
          }
        }
      }

      // Background color
      let background = '#FFFFFF';
      const bgEl = getElementsByLocalName(slideDoc, 'bg')[0];
      if (bgEl) {
        const srgb = getElementsByLocalName(bgEl, 'srgbClr')[0];
        if (srgb?.getAttribute('val')) {
          background = `#${srgb.getAttribute('val')}`;
        }
      }

      const texts: PptTextElement[] = [];
      const images: PptImageElement[] = [];

      const spTree = getElementsByLocalName(slideDoc, 'spTree')[0];
      if (spTree) {
        let placeholderFallbackY = 12;

        for (const child of Array.from(spTree.children)) {
          if (child.localName === 'sp') {
            const txBody = getDirectChildByLocalName(child, 'txBody');
            if (!txBody) continue;

            const cNvPr = getElementsByLocalName(child, 'cNvPr')[0];
            const spId = cNvPr?.getAttribute('id') || `sp-${idx}-${texts.length}`;

            const paragraphs = getElementsByLocalName(txBody, 'p');
            const lines: string[] = [];
            let fontSize = 18;
            let bold = false;
            let color = '#0F172A';
            let align: 'left' | 'center' | 'right' = 'left';
            let styleCaptured = false;

            for (const p of paragraphs) {
              const pPr = getDirectChildByLocalName(p, 'pPr');
              if (!styleCaptured && pPr?.getAttribute('algn')) {
                align = mapAlignFromPpt(pPr.getAttribute('algn'));
              }
              const runs = getElementsByLocalName(p, 'r');
              let lineText = '';
              for (const r of runs) {
                const rPr = getDirectChildByLocalName(r, 'rPr');
                if (!styleCaptured && rPr) {
                  const szAttr = rPr.getAttribute('sz');
                  if (szAttr && Number(szAttr) > 0) fontSize = Math.round(Number(szAttr) / 100);
                  if (rPr.getAttribute('b') === '1' || rPr.getAttribute('b') === 'true') bold = true;
                  const srgb = getElementsByLocalName(rPr, 'srgbClr')[0];
                  if (srgb?.getAttribute('val')) color = `#${srgb.getAttribute('val')}`;
                  styleCaptured = true;
                }
                for (const t of getElementsByLocalName(r, 't')) {
                  lineText += t.textContent ?? '';
                }
              }
              if (runs.length === 0) {
                for (const t of getElementsByLocalName(p, 't')) {
                  lineText += t.textContent ?? '';
                }
              }
              lines.push(lineText);
            }

            const fullText = lines.join('\n');
            if (!fullText.trim()) continue;

            // Bounding box
            const spPr = getDirectChildByLocalName(child, 'spPr');
            const xfrm = spPr ? getDirectChildByLocalName(spPr, 'xfrm') : undefined;
            const off = xfrm ? getDirectChildByLocalName(xfrm, 'off') : undefined;
            const ext = xfrm ? getDirectChildByLocalName(xfrm, 'ext') : undefined;

            let x = 8;
            let y = placeholderFallbackY;
            let w = 84;
            let h = 18;

            if (off && ext) {
              const ox = Number(off.getAttribute('x') ?? 0);
              const oy = Number(off.getAttribute('y') ?? 0);
              const ecx = Number(ext.getAttribute('cx') ?? 0);
              const ecy = Number(ext.getAttribute('cy') ?? 0);
              if (ecx > 0 && ecy > 0) {
                x = Math.max(0, Math.min(95, (ox / slideWidthEmu) * 100));
                y = Math.max(0, Math.min(95, (oy / slideHeightEmu) * 100));
                w = Math.max(8, Math.min(100 - x, (ecx / slideWidthEmu) * 100));
                h = Math.max(6, Math.min(100 - y, (ecy / slideHeightEmu) * 100));
              }
            } else {
              // Placeholder fallback layout
              const ph = getElementsByLocalName(child, 'ph')[0];
              const phType = ph?.getAttribute('type') ?? '';
              if (phType === 'ctrTitle' || phType === 'title') {
                x = 8;
                y = 10;
                w = 84;
                h = 18;
                if (!styleCaptured) fontSize = 28;
              } else if (phType === 'subTitle') {
                x = 10;
                y = 34;
                w = 80;
                h = 16;
              } else {
                y = placeholderFallbackY;
                h = 22;
                placeholderFallbackY = Math.min(72, placeholderFallbackY + 24);
              }
            }

            texts.push({
              id: `txt-${idx}-${spId}`,
              originalSpId: spId,
              text: fullText,
              x,
              y,
              w,
              h,
              fontSize,
              bold,
              color,
              align,
            });
          } else if (child.localName === 'pic') {
            const blip = getElementsByLocalName(child, 'blip')[0];
            const embedId = blip?.getAttributeNS(NS_R, 'embed') || blip?.getAttribute('r:embed');
            if (!embedId || !slideRelMap.has(embedId)) continue;
            const mediaPath = slideRelMap.get(embedId)!;
            const mediaFile = zip.file(mediaPath);
            if (!mediaFile) continue;

            const mediaBytes = await mediaFile.async('uint8array');
            const src = uint8ToDataUrl(mediaBytes, guessImageMime(mediaPath));

            const spPr = getDirectChildByLocalName(child, 'spPr');
            const xfrm = spPr ? getDirectChildByLocalName(spPr, 'xfrm') : undefined;
            const off = xfrm ? getDirectChildByLocalName(xfrm, 'off') : undefined;
            const ext = xfrm ? getDirectChildByLocalName(xfrm, 'ext') : undefined;
            const ox = Number(off?.getAttribute('x') ?? 0);
            const oy = Number(off?.getAttribute('y') ?? 0);
            const ecx = Number(ext?.getAttribute('cx') ?? slideWidthEmu * 0.4);
            const ecy = Number(ext?.getAttribute('cy') ?? slideHeightEmu * 0.4);

            images.push({
              id: `img-${idx}-${images.length}`,
              src,
              x: (ox / slideWidthEmu) * 100,
              y: (oy / slideHeightEmu) * 100,
              w: Math.max(5, (ecx / slideWidthEmu) * 100),
              h: Math.max(5, (ecy / slideHeightEmu) * 100),
            });
          }
        }
      }

      slides.push({
        id: `slide-${idx + 1}`,
        originalSlidePath: slidePath,
        background,
        texts,
        images,
        deletedSpIds: [],
      });
    }

    const session = new PptxSession(zip, slideWidthEmu, slideHeightEmu);
    return {
      session,
      deck: {
        slideWidthEmu,
        slideHeightEmu,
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
    const nvPr = doc.createElementNS(NS_P, 'p:nvPr');
    nvSpPr.append(cNvPr, cNvSpPr, nvPr);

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
    spPr.append(xfrm, prstGeom, doc.createElementNS(NS_A, 'a:noFill'));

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
    const cNvPicPr = doc.createElementNS(NS_P, 'p:cNvPicPr');
    const nvPr = doc.createElementNS(NS_P, 'p:nvPr');
    nvPicPr.append(cNvPr, cNvPicPr, nvPr);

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

  async exportBytes(slides: PptSlideModel[]): Promise<Uint8Array> {
    // Work on a cloned zip buffer so multiple saves remain idempotent
    const clonedBuf = await this.zip.generateAsync({ type: 'uint8array' });
    const outZip = await JSZip.loadAsync(clonedBuf);

    const ctStr = await outZip.file('[Content_Types].xml')?.async('string');
    const ctDoc = ctStr ? parseXml(ctStr) : null;

    const presStr = await outZip.file('ppt/presentation.xml')?.async('string');
    const presRelsStr = await outZip.file('ppt/_rels/presentation.xml.rels')?.async('string');
    const presDoc = presStr ? parseXml(presStr) : null;
    const presRelsDoc = presRelsStr ? parseXml(presRelsStr) : null;

    // Determine highest existing slide number & media number
    let maxSlideNum = 0;
    let maxMediaNum = 0;
    for (const filePath of Object.keys(outZip.files)) {
      const sm = filePath.match(/^ppt\/slides\/slide(\d+)\.xml$/i);
      if (sm) maxSlideNum = Math.max(maxSlideNum, Number(sm[1]));
      const mm = filePath.match(/^ppt\/media\/image(\d+)\./i);
      if (mm) maxMediaNum = Math.max(maxMediaNum, Number(mm[1]));
    }

    // Track existing presentation relationships (target -> rId)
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

    // Find a slideLayout target to reference for newly created slides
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

      // Patch the slide XML
      const slideXmlStr = await outZip.file(slidePath)!.async('string');
      const slideDoc = parseXml(slideXmlStr);
      const cSld = getElementsByLocalName(slideDoc, 'cSld')[0];
      const spTree = getElementsByLocalName(slideDoc, 'spTree')[0];
      if (!spTree || !cSld) continue;

      // Update background color if modified or new slide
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

      // Compute max shape id on slide
      let maxSpId = 10;
      for (const cNvPr of getElementsByLocalName(spTree, 'cNvPr')) {
        const num = Number(cNvPr.getAttribute('id') ?? 0);
        if (num > maxSpId) maxSpId = num;
      }

      // Remove deleted shapes
      const deletedSet = new Set(slide.deletedSpIds);
      for (const child of Array.from(spTree.children)) {
        if (child.localName === 'sp') {
          const cNvPr = getElementsByLocalName(child, 'cNvPr')[0];
          const spId = cNvPr?.getAttribute('id');
          if (spId && deletedSet.has(spId)) {
            spTree.removeChild(child);
          }
        }
      }

      // Patch existing text boxes & append new ones
      for (const txt of slide.texts) {
        if (txt.isNew || !txt.originalSpId) {
          maxSpId += 1;
          spTree.appendChild(this.createSpElement(slideDoc, maxSpId, txt));
        } else if (txt.modified) {
          const spEl = Array.from(spTree.children).find((ch) => {
            if (ch.localName !== 'sp') return false;
            const cNvPr = getElementsByLocalName(ch, 'cNvPr')[0];
            return cNvPr?.getAttribute('id') === txt.originalSpId;
          });
          if (!spEl) continue;

          // Update geometry if xfrm exists
          const spPr = getDirectChildByLocalName(spEl, 'spPr');
          const xfrm = spPr ? getDirectChildByLocalName(spPr, 'xfrm') : undefined;
          if (xfrm) {
            const off = getDirectChildByLocalName(xfrm, 'off');
            const ext = getDirectChildByLocalName(xfrm, 'ext');
            if (off && ext) {
              off.setAttribute('x', String(Math.round((txt.x / 100) * this.slideWidthEmu)));
              off.setAttribute('y', String(Math.round((txt.y / 100) * this.slideHeightEmu)));
              ext.setAttribute('cx', String(Math.round((txt.w / 100) * this.slideWidthEmu)));
              ext.setAttribute('cy', String(Math.round((txt.h / 100) * this.slideHeightEmu)));
            }
          }

          // Replace paragraphs inside txBody
          const txBody = getDirectChildByLocalName(spEl, 'txBody');
          if (txBody) {
            for (const p of Array.from(txBody.children).filter((c) => c.localName === 'p')) {
              txBody.removeChild(p);
            }
            for (const p of this.buildTextParagraphs(slideDoc, txt)) {
              txBody.appendChild(p);
            }
          }
        }
      }

      // Append newly added images
      const newImages = slide.images.filter((im) => im.isNew);
      if (newImages.length > 0) {
        const slideFileName = slidePath.split('/').pop()!;
        const relsPath = `ppt/slides/_rels/${slideFileName}.rels`;
        const relsStr =
          (await outZip.file(relsPath)?.async('string')) ||
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_REL}"/>`;
        const relsDoc = parseXml(relsStr);
        let maxSlideRId = 1;
        for (const r of getElementsByLocalName(relsDoc, 'Relationship')) {
          const m = (r.getAttribute('Id') || '').match(/rId(\d+)/);
          if (m) maxSlideRId = Math.max(maxSlideRId, Number(m[1]));
        }

        for (const img of newImages) {
          const parsed = parseDataUrl(img.src);
          if (!parsed) continue;
          maxMediaNum += 1;
          const mediaFileName = `image${maxMediaNum}.${parsed.ext}`;
          outZip.file(`ppt/media/${mediaFileName}`, parsed.bytes);
          ensureContentTypeExt(parsed.ext, parsed.mime);

          maxSlideRId += 1;
          const imgRId = `rId${maxSlideRId}`;
          const relEl = relsDoc.createElementNS(NS_REL, 'Relationship');
          relEl.setAttribute('Id', imgRId);
          relEl.setAttribute(
            'Type',
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
          );
          relEl.setAttribute('Target', `../media/${mediaFileName}`);
          relsDoc.documentElement.appendChild(relEl);

          maxSpId += 1;
          spTree.appendChild(this.createPicElement(slideDoc, maxSpId, imgRId, img));
        }

        outZip.file(relsPath, serializeXml(relsDoc));
      }

      outZip.file(slidePath, serializeXml(slideDoc));
    }

    // Update <p:sldIdLst> order in ppt/presentation.xml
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
