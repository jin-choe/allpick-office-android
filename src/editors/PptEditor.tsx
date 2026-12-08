import { forwardRef, useEffect, useImperativeHandle, useLayoutEffect, useMemo, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDown,
  ArrowLeft,
  ArrowRight,
  ArrowUp,
  Bold,
  ChevronDown,
  ChevronUp,
  Copy,
  Image as ImageIcon,
  ImagePlus,
  Layers,
  Maximize2,
  Minus,
  PaintBucket,
  Plus,
  RefreshCw,
  Replace,
  Search,
  Table as TableIcon,
  Trash2,
  Type,
  X,
} from 'lucide-react';
import {
  PptxSession,
  type PptElement,
  type PptImageElement,
  type PptSlideModel,
  type PptTableElement,
  type PptTextElement,
} from '../engines/pptxEngine';
import { usePinchZoom } from '../hooks/usePinchZoom';
import type { EditorHandle } from '../types/document';

interface PptEditorProps {
  data: Uint8Array;
  onDirtyChange: (dirty: boolean) => void;
}

interface PptSearchMatch {
  slideIdx: number;
  elementId: string;
  kind: 'text' | 'table';
  rowIdx?: number;
  colIdx?: number;
}

function renderHighlightedText(text: string, query: string): React.ReactNode {
  const q = query.trim();
  if (!q) return text;
  const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const parts = text.split(new RegExp(`(${escaped})`, 'gi'));
  if (parts.length <= 1) return text;
  return parts.map((part, idx) =>
    part.toLowerCase() === q.toLowerCase() ? (
      <mark key={idx} className="rounded-xs bg-amber-300 px-0.5 text-slate-950">
        {part}
      </mark>
    ) : (
      part
    ),
  );
}

const SLIDE_BG_SWATCHES = ['#FFFFFF', '#F8FAFC', '#EFF6FF', '#FEFCE8', '#0F172A', '#1E293B'];
const TEXT_COLOR_SWATCHES = ['#0F172A', '#FFFFFF', '#1E40AF', '#DC2626', '#047857', '#D97706'];
const MIN_ZOOM = 0.5;
const MAX_ZOOM = 3.0;
const PT_TO_PX = 96 / 72;
const PPT_FONT_STACK = "'Malgun Gothic', 'Apple SD Gothic Neo', 'Noto Sans KR', 'Pretendard', -apple-system, BlinkMacSystemFont, sans-serif";

/**
 * Two-pass DOM auto-fit text box for PowerPoint slides.
 * Measures exact unscaled 96-DPI text layout before paint (useLayoutEffect) and smoothly
 * adjusts --fit-scale so Android/web font metrics differences NEVER clip text or push
 * tight single-line titles onto an unwanted second line.
 */
function PptTextBox({
  el,
  baseStyle,
  isInteractive,
  isSelected,
  showSearch,
  searchQuery,
  onSelect,
}: {
  el: PptTextElement;
  baseStyle: React.CSSProperties;
  isInteractive: boolean;
  isSelected: boolean;
  showSearch: boolean;
  searchQuery: string;
  onSelect: () => void;
}) {
  const boxRef = useRef<HTMLDivElement>(null);
  const contentRef = useRef<HTMLDivElement>(null);
  const [fitScale, setFitScale] = useState(1);

  const pad = el.paddingPt ?? { t: 3.6, r: 7.2, b: 3.6, l: 7.2 };
  const isNoWrap = el.wrapMode === 'none';
  const isTransparentAutoShape = el.autofit === 'shape' && !el.fillColor && !el.borderColor;
  const sig = `${el.id}|${el.text}|${el.fontSize}|${el.w.toFixed(2)}|${el.h.toFixed(2)}|${el.wrapMode ?? 'square'}|${el.autofit ?? 'none'}`;

  useLayoutEffect(() => {
    const box = boxRef.current;
    const content = contentRef.current;
    if (!box || !content || !el.hasText) {
      setFitScale(1);
      return;
    }

    content.style.setProperty('--fit-scale', '1');

    const padX = (pad.l + pad.r) * PT_TO_PX;
    const padY = (pad.t + pad.b) * PT_TO_PX;
    const availW = Math.max(8, box.clientWidth - padX);
    const availH = Math.max(8, box.clientHeight - padY);

    // 1. Single-line anti-orphan guard: if a single-paragraph text box wrapped only slightly
    // (<= 18% wider than box) due to Android Noto Sans KR vs Windows Malgun Gothic metrics,
    // gently shrink just enough to keep it on one crisp line!
    if (
      !isNoWrap &&
      el.paragraphs.length === 1 &&
      !el.paragraphs[0].text.includes('\n') &&
      el.paragraphs[0].text.trim().length > 0 &&
      el.paragraphs[0].text.trim().length <= 50
    ) {
      const pEl = content.firstElementChild as HTMLElement | null;
      if (pEl) {
        const prevWs = pEl.style.whiteSpace;
        pEl.style.whiteSpace = 'nowrap';
        const singleLineW = pEl.scrollWidth;
        const singleLineH = pEl.scrollHeight;
        pEl.style.whiteSpace = prevWs;

        // If it wrapped at 1.0 (scrollHeight > singleLineH * 1.4) yet barely exceeded availW (<= 1.18x),
        // snap it cleanly back onto 1 line!
        if (
          content.scrollHeight > singleLineH * 1.4 &&
          singleLineW > availW &&
          singleLineW <= availW * 1.18 &&
          availH <= singleLineH * 2.2
        ) {
          const snapScale = Math.max(0.82, Math.floor(((availW - 2) / singleLineW) * 1000) / 1000);
          content.style.setProperty('--fit-scale', String(snapScale));
          if (content.scrollHeight <= availH + 2 && content.scrollWidth <= availW + 2) {
            setFitScale(snapScale);
            return;
          }
          content.style.setProperty('--fit-scale', '1');
        }
      }
    }

    const doesOverflow = () => {
      const sw = content.scrollWidth;
      const sh = content.scrollHeight;
      if (isNoWrap) {
        return sw > availW + 2 || (!isTransparentAutoShape && sh > availH + 2);
      }
      if (isTransparentAutoShape) {
        return sw > availW + 2;
      }
      return sh > availH + 2 || sw > availW + 2;
    };

    if (!doesOverflow()) {
      setFitScale(1);
      return;
    }

    // 2. Two-pass binary search for exact optimal --fit-scale (0.42 ~ 1.0, 7 steps = <0.5ms before paint)
    let lo = isTransparentAutoShape ? 0.72 : 0.42;
    let hi = 1.0;
    let best = lo;
    for (let iter = 0; iter < 7; iter++) {
      const mid = Math.round(((lo + hi) / 2) * 1000) / 1000;
      content.style.setProperty('--fit-scale', String(mid));
      if (doesOverflow()) {
        hi = mid;
      } else {
        best = mid;
        lo = mid;
      }
    }

    const finalScale = Math.round(best * 1000) / 1000;
    content.style.setProperty('--fit-scale', String(finalScale));
    setFitScale(finalScale);
  }, [sig, el.hasText, isNoWrap, isTransparentAutoShape, pad.l, pad.r, pad.t, pad.b]);

  const radiusStyle =
    el.shapeGeom === 'ellipse'
      ? '9999px'
      : el.shapeGeom === 'roundRect'
        ? '10px'
        : '0px';
  const justifyContent =
    el.vAlign === 'middle' ? 'center' : el.vAlign === 'bottom' ? 'flex-end' : 'flex-start';

  // Avoid harsh clipping on transparent text boxes & shape-autofit text boxes
  const overflowMode: React.CSSProperties['overflow'] =
    isTransparentAutoShape || (isNoWrap && !el.fillColor && !el.borderColor)
      ? 'visible'
      : 'hidden';

  return (
    <div
      ref={boxRef}
      data-ppt-textbox="true"
      data-fit-scale={fitScale}
      onClick={
        isInteractive
          ? (e) => {
              e.stopPropagation();
              onSelect();
            }
          : undefined
      }
      style={{
        ...baseStyle,
        height: isTransparentAutoShape ? 'auto' : baseStyle.height,
        minHeight: isTransparentAutoShape ? baseStyle.height : undefined,
        backgroundColor: el.fillColor || 'transparent',
        border: el.borderColor ? `1.5px solid ${el.borderColor}` : undefined,
        borderRadius: radiusStyle,
        display: 'flex',
        flexDirection: 'column',
        justifyContent,
        padding: `${pad.t * PT_TO_PX}px ${pad.r * PT_TO_PX}px ${pad.b * PT_TO_PX}px ${pad.l * PT_TO_PX}px`,
        overflow: overflowMode,
        boxSizing: 'border-box',
        fontFamily: PPT_FONT_STACK,
        letterSpacing: '-0.02em',
      }}
      className={`${isInteractive ? 'cursor-pointer' : 'pointer-events-none'} ${
        isSelected
          ? 'ring-4 ring-orange-500 ring-offset-2'
          : isInteractive && el.hasText
            ? 'hover:ring-2 hover:ring-orange-400/70'
            : ''
      }`}
    >
      {el.hasText && (
        <div
          ref={contentRef}
          style={{ ['--fit-scale' as string]: String(fitScale), width: '100%' }}
        >
          {el.paragraphs.map((p, pIdx) => {
            const paraFontPx = p.fontSizePt * PT_TO_PX;
            const hasRuns = p.runs && p.runs.length > 0;
            const marginTopPx = pIdx > 0 && p.spaceBeforePt ? p.spaceBeforePt * PT_TO_PX : 0;
            const marginBottomPx = p.spaceAfterPt ? p.spaceAfterPt * PT_TO_PX : 0;
            return (
              <div
                key={pIdx}
                style={{
                  fontSize: `calc(${paraFontPx}px * var(--fit-scale, 1))`,
                  lineHeight: p.lineHeight ?? 1.15,
                  marginTop: marginTopPx ? `calc(${marginTopPx}px * var(--fit-scale, 1))` : undefined,
                  marginBottom: marginBottomPx ? `calc(${marginBottomPx}px * var(--fit-scale, 1))` : undefined,
                  color: p.color,
                  fontWeight: p.bold ? 700 : 400,
                  fontStyle: p.italic ? 'italic' : 'normal',
                  textAlign: p.align,
                  whiteSpace: isNoWrap ? 'nowrap' : 'pre-wrap',
                  wordBreak: 'normal',
                  overflowWrap: isNoWrap ? 'normal' : 'break-word',
                }}
              >
                {p.bullet ? '• ' : ''}
                {hasRuns
                  ? p.runs!.map((r, rIdx) => (
                      <span
                        key={rIdx}
                        style={{
                          fontSize: `calc(${r.fontSizePt * PT_TO_PX}px * var(--fit-scale, 1))`,
                          fontWeight: r.bold ? 700 : 400,
                          fontStyle: r.italic ? 'italic' : 'normal',
                          color: r.color,
                        }}
                      >
                        {showSearch && searchQuery.trim()
                          ? renderHighlightedText(r.text, searchQuery)
                          : r.text}
                      </span>
                    ))
                  : showSearch && searchQuery.trim()
                    ? renderHighlightedText(p.text || '\u00A0', searchQuery)
                    : p.text || '\u00A0'}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

/**
 * PowerPoint Table renderer with exact <a:tblGrid> colgroup widths + Two-Pass DOM Auto-Fit
 * so table cells never squash or clip text on mobile/web fonts.
 */
function PptTableBox({
  el,
  baseStyle,
  isInteractive,
  isSelected,
  showSearch,
  searchQuery,
  onSelect,
}: {
  el: PptTableElement;
  baseStyle: React.CSSProperties;
  isInteractive: boolean;
  isSelected: boolean;
  showSearch: boolean;
  searchQuery: string;
  onSelect: () => void;
}) {
  const boxRef = useRef<HTMLDivElement>(null);
  const tblRef = useRef<HTMLTableElement>(null);
  const [tblScale, setTblScale] = useState(1);

  const sig = `${el.id}|${el.rows.length}|${el.w.toFixed(2)}|${el.h.toFixed(2)}|${el.rows
    .map((r) => r.map((c) => c.text).join('|'))
    .join(';')}`;

  useLayoutEffect(() => {
    const box = boxRef.current;
    const tbl = tblRef.current;
    if (!box || !tbl) {
      setTblScale(1);
      return;
    }

    tbl.style.setProperty('--tbl-fit-scale', '1');
    const availW = box.clientWidth;
    const availH = box.clientHeight;
    if (availW <= 0 || availH <= 0) return;

    const overflows = () => tbl.scrollHeight > availH + 2 || tbl.scrollWidth > availW + 2;
    if (!overflows()) {
      setTblScale(1);
      return;
    }

    let lo = 0.48;
    let hi = 1.0;
    let best = lo;
    for (let i = 0; i < 6; i++) {
      const mid = Math.round(((lo + hi) / 2) * 1000) / 1000;
      tbl.style.setProperty('--tbl-fit-scale', String(mid));
      if (overflows()) hi = mid;
      else {
        best = mid;
        lo = mid;
      }
    }
    const finalScale = Math.round(best * 1000) / 1000;
    tbl.style.setProperty('--tbl-fit-scale', String(finalScale));
    setTblScale(finalScale);
  }, [sig]);

  return (
    <div
      ref={boxRef}
      data-ppt-table="true"
      data-fit-scale={tblScale}
      onClick={
        isInteractive
          ? (e) => {
              e.stopPropagation();
              onSelect();
            }
          : undefined
      }
      style={{ ...baseStyle, fontFamily: PPT_FONT_STACK, letterSpacing: '-0.02em' }}
      className={`overflow-hidden ${isInteractive ? 'cursor-pointer' : 'pointer-events-none'} ${
        isSelected
          ? 'ring-4 ring-emerald-500 ring-offset-2'
          : isInteractive
            ? 'hover:ring-2 hover:ring-emerald-400'
            : ''
      }`}
    >
      <table
        ref={tblRef}
        style={{ ['--tbl-fit-scale' as string]: String(tblScale) }}
        className="h-full w-full border-collapse table-fixed"
      >
        {el.colWidthPcts && el.colWidthPcts.length > 0 && (
          <colgroup>
            {el.colWidthPcts.map((pct, idx) => (
              <col key={idx} style={{ width: `${pct}%` }} />
            ))}
          </colgroup>
        )}
        <tbody>
          {el.rows.map((row, ri) => (
            <tr key={ri}>
              {row.map((cell, ci) =>
                cell.skip ? null : (
                  <td
                    key={ci}
                    colSpan={cell.colSpan && cell.colSpan > 1 ? cell.colSpan : undefined}
                    rowSpan={cell.rowSpan && cell.rowSpan > 1 ? cell.rowSpan : undefined}
                    style={{
                      backgroundColor: cell.fillColor || 'rgba(255,255,255,0.85)',
                      color: cell.color,
                      fontWeight: cell.bold ? 700 : 400,
                      fontSize: `calc(${cell.fontSizePt * PT_TO_PX}px * var(--tbl-fit-scale, 1))`,
                      lineHeight: 1.15,
                    }}
                    className="overflow-hidden border border-slate-300/80 px-1.5 py-0.5 align-middle break-words"
                  >
                    {showSearch && searchQuery.trim()
                      ? renderHighlightedText(cell.text, searchQuery)
                      : cell.text}
                  </td>
                ),
              )}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

export const PptEditor = forwardRef<EditorHandle, PptEditorProps>(function PptEditor(
  { data, onDirtyChange },
  ref,
) {
  const sessionRef = useRef<PptxSession | null>(null);
  const addImageInputRef = useRef<HTMLInputElement>(null);
  const replaceImageInputRef = useRef<HTMLInputElement>(null);
  const slideStageRef = useRef<HTMLDivElement>(null);
  const viewportWrapRef = useRef<HTMLDivElement>(null);
  const stageScrollRef = useRef<HTMLDivElement>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);

  const [slides, setSlides] = useState<PptSlideModel[]>([]);
  const [aspectRatio, setAspectRatio] = useState(16 / 9);
  const [slideWidthPt, setSlideWidthPt] = useState(720);
  const [baseStageWidth, setBaseStageWidth] = useState(360);
  const [zoom, setZoom] = useState(1);

  // Search & Replace state
  const [showSearch, setShowSearch] = useState(false);
  const [showReplace, setShowReplace] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [activeMatchIdx, setActiveMatchIdx] = useState(0);

  usePinchZoom(stageScrollRef, {
    min: MIN_ZOOM,
    max: MAX_ZOOM,
    zoom,
    setZoom,
    step: 0.02,
  });

  const [activeIdx, setActiveIdx] = useState(0);
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [showBgPicker, setShowBgPicker] = useState(false);
  const [showElementsList, setShowElementsList] = useState(false);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);

  // Measure available slide viewport width for exact proportional PowerPoint scaling
  useEffect(() => {
    const el = viewportWrapRef.current;
    if (!el) return;
    const measure = () => {
      const w = Math.max(260, Math.min(el.clientWidth - 16, 840));
      setBaseStageWidth(w);
    };
    measure();
    const obs = new ResizeObserver(measure);
    obs.observe(el);
    return () => obs.disconnect();
  }, [loading]);

  useEffect(() => {
    let cancelled = false;
    async function loadDeck() {
      setLoading(true);
      setError(null);
      try {
        const { session, deck } = await PptxSession.load(data);
        if (!cancelled) {
          sessionRef.current = session;
          setAspectRatio(deck.aspectRatio || 16 / 9);
          setSlideWidthPt(deck.slideWidthPt || 720);
          setSlides(deck.slides);
          setActiveIdx(0);
          setSelectedId(null);
          setZoom(1);
          setSearchQuery('');
          setShowSearch(false);
          setShowReplace(false);
          onDirtyChange(false);
        }
      } catch (err) {
        if (!cancelled) {
          setError(err instanceof Error ? err.message : 'PowerPoint 파일을 읽지 못했습니다.');
        }
      } finally {
        if (!cancelled) setLoading(false);
      }
    }
    loadDeck();
    return () => {
      cancelled = true;
    };
  }, [data]);

  useImperativeHandle(
    ref,
    () => ({
      exportBytes: async () => {
        if (!sessionRef.current) throw new Error('PPT 파일이 로드되지 않았습니다.');
        return sessionRef.current.exportBytes(slides);
      },
    }),
    [slides],
  );

  const activeSlide = slides[activeIdx];
  const selectedEl: PptElement | null =
    activeSlide?.elements.find((e) => e.id === selectedId) ?? null;

  // All-slides search across text boxes and tables
  const searchMatches = useMemo<PptSearchMatch[]>(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return [];
    const results: PptSearchMatch[] = [];
    slides.forEach((slide, sIdx) => {
      for (const el of slide.elements) {
        if (el.kind === 'text' && el.hasText && el.text.toLowerCase().includes(q)) {
          results.push({ slideIdx: sIdx, elementId: el.id, kind: 'text' });
        } else if (el.kind === 'table') {
          el.rows.forEach((row, rIdx) => {
            row.forEach((cell, cIdx) => {
              if (cell.text.toLowerCase().includes(q)) {
                results.push({ slideIdx: sIdx, elementId: el.id, kind: 'table', rowIdx: rIdx, colIdx: cIdx });
              }
            });
          });
        }
      }
    });
    return results;
  }, [slides, searchQuery]);

  const jumpToMatch = (idx: number) => {
    if (searchMatches.length === 0) return;
    const normalized = ((idx % searchMatches.length) + searchMatches.length) % searchMatches.length;
    setActiveMatchIdx(normalized);
    const match = searchMatches[normalized];
    setActiveIdx(match.slideIdx);
    setSelectedId(match.elementId);
  };

  useEffect(() => {
    if (searchQuery.trim() && searchMatches.length > 0) {
      setActiveMatchIdx(0);
      const first = searchMatches[0];
      setActiveIdx(first.slideIdx);
      setSelectedId(first.elementId);
    } else {
      setActiveMatchIdx(0);
    }
  }, [searchQuery]);

  const replaceInPptElement = (el: PptElement, regex: RegExp, replacement: string): PptElement => {
    if (el.kind === 'text' && el.hasText) {
      const nextText = el.text.replace(regex, replacement);
      if (nextText === el.text) return el;
      const nextParagraphs = el.paragraphs.map((p) => ({
        ...p,
        text: p.text.replace(regex, replacement),
        runs: p.runs?.map((r) => ({ ...r, text: r.text.replace(regex, replacement) })),
      }));
      return { ...el, text: nextText, paragraphs: nextParagraphs, modified: true };
    }
    if (el.kind === 'table') {
      let changed = false;
      const nextRows = el.rows.map((row) =>
        row.map((cell) => {
          const next = cell.text.replace(regex, replacement);
          if (next !== cell.text) changed = true;
          return { ...cell, text: next };
        }),
      );
      return changed ? { ...el, rows: nextRows, modified: true } : el;
    }
    return el;
  };

  const handleReplaceCurrent = () => {
    const q = searchQuery.trim();
    if (!q || searchMatches.length === 0) return;
    const match = searchMatches[activeMatchIdx];
    if (!match) return;
    const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(escaped, 'gi');
    setSlides((prev) =>
      prev.map((slide, sIdx) =>
        sIdx !== match.slideIdx
          ? slide
          : {
              ...slide,
              elements: slide.elements.map((el) =>
                el.id === match.elementId ? replaceInPptElement(el, regex, replaceText) : el,
              ),
            },
      ),
    );
    onDirtyChange(true);
  };

  const handleReplaceAll = () => {
    const q = searchQuery.trim();
    if (!q || searchMatches.length === 0) return;
    const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(escaped, 'gi');
    setSlides((prev) =>
      prev.map((slide) => ({
        ...slide,
        elements: slide.elements.map((el) => replaceInPptElement(el, regex, replaceText)),
      })),
    );
    onDirtyChange(true);
  };

  const updateActiveSlide = (updater: (slide: PptSlideModel) => PptSlideModel) => {
    setSlides((prev) => prev.map((s, idx) => (idx === activeIdx ? updater(s) : s)));
    onDirtyChange(true);
  };

  const updateSelectedText = (patch: Partial<PptTextElement>, geomChanged = false) => {
    if (!selectedEl || selectedEl.kind !== 'text') return;
    updateActiveSlide((slide) => ({
      ...slide,
      elements: slide.elements.map((el) => {
        if (el.id !== selectedEl.id || el.kind !== 'text') return el;
        const nextText = patch.text !== undefined ? patch.text : el.text;
        const nextFont = patch.fontSize !== undefined ? patch.fontSize : el.fontSize;
        const nextBold = patch.bold !== undefined ? patch.bold : el.bold;
        const nextColor = patch.color !== undefined ? patch.color : el.color;
        const nextAlign = patch.align !== undefined ? patch.align : el.align;
        const textOrStyleChanged =
          patch.text !== undefined ||
          patch.fontSize !== undefined ||
          patch.bold !== undefined ||
          patch.color !== undefined ||
          patch.align !== undefined;

        const nextParagraphs = textOrStyleChanged
          ? nextText.split('\n').map((line) => ({
              text: line,
              align: nextAlign,
              fontSizePt: nextFont,
              bold: nextBold,
              italic: false,
              color: nextColor,
            }))
          : el.paragraphs;

        return {
          ...el,
          ...patch,
          paragraphs: nextParagraphs,
          hasText: nextText.trim().length > 0,
          modified: el.modified || textOrStyleChanged,
          geomModified: el.geomModified || geomChanged,
        };
      }),
    }));
  };

  const updateSelectedImage = (patch: Partial<PptImageElement>, geomChanged = false) => {
    if (!selectedEl || selectedEl.kind !== 'image') return;
    updateActiveSlide((slide) => ({
      ...slide,
      elements: slide.elements.map((el) =>
        el.id === selectedEl.id && el.kind === 'image'
          ? { ...el, ...patch, geomModified: el.geomModified || geomChanged }
          : el,
      ),
    }));
  };

  const updateTableCell = (tableId: string, rIdx: number, cIdx: number, value: string) => {
    updateActiveSlide((slide) => ({
      ...slide,
      elements: slide.elements.map((el) => {
        if (el.id !== tableId || el.kind !== 'table') return el;
        const nextRows = el.rows.map((row, ri) =>
          ri === rIdx
            ? row.map((cell, ci) => (ci === cIdx ? { ...cell, text: value } : cell))
            : row,
        );
        return { ...el, rows: nextRows, modified: true };
      }),
    }));
  };

  const handleAddTextBox = () => {
    const newId = `new-txt-${Date.now()}`;
    const isDarkBg = activeSlide?.background === '#0F172A' || activeSlide?.background === '#1E293B';
    const color = isDarkBg ? '#FFFFFF' : '#0F172A';
    const newBox: PptTextElement = {
      kind: 'text',
      id: newId,
      text: '새 텍스트를 입력하세요',
      paragraphs: [
        {
          text: '새 텍스트를 입력하세요',
          align: 'left',
          fontSizePt: 20,
          bold: false,
          italic: false,
          color,
        },
      ],
      x: 12,
      y: 38,
      w: 76,
      h: 16,
      rotation: 0,
      fontSize: 20,
      bold: false,
      color,
      align: 'left',
      vAlign: 'top',
      shapeGeom: 'rect',
      hasText: true,
      isNew: true,
      modified: true,
    };
    updateActiveSlide((slide) => ({
      ...slide,
      elements: [...slide.elements, newBox],
    }));
    setSelectedId(newId);
  };

  const handleDeleteSelected = () => {
    if (!selectedEl) return;
    const origId = 'originalSpId' in selectedEl ? selectedEl.originalSpId : undefined;
    updateActiveSlide((slide) => ({
      ...slide,
      elements: slide.elements.filter((e) => e.id !== selectedEl.id),
      deletedSpIds: origId ? [...slide.deletedSpIds, origId] : slide.deletedSpIds,
    }));
    setSelectedId(null);
  };

  const handleAddImage = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        const newId = `new-img-${Date.now()}`;
        const newImg: PptImageElement = {
          kind: 'image',
          id: newId,
          src: reader.result,
          x: 25,
          y: 25,
          w: 45,
          h: 45,
          rotation: 0,
          isNew: true,
        };
        updateActiveSlide((slide) => ({
          ...slide,
          elements: [...slide.elements, newImg],
        }));
        setSelectedId(newId);
      }
    };
    reader.readAsDataURL(file);
  };

  const handleReplaceImage = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file || !selectedEl || selectedEl.kind !== 'image') return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        updateSelectedImage({ src: reader.result, imageReplaced: true }, false);
      }
    };
    reader.readAsDataURL(file);
  };

  const handleAddSlide = () => {
    const tId = `new-title-${Date.now()}`;
    const bId = `new-body-${Date.now() + 1}`;
    const newSlide: PptSlideModel = {
      id: `new-slide-${Date.now()}`,
      background: '#FFFFFF',
      backgroundModified: true,
      masterElements: [],
      elements: [
        {
          kind: 'text',
          id: tId,
          text: '새 슬라이드 제목',
          paragraphs: [
            { text: '새 슬라이드 제목', align: 'left', fontSizePt: 28, bold: true, italic: false, color: '#0F172A' },
          ],
          x: 8,
          y: 10,
          w: 84,
          h: 16,
          rotation: 0,
          fontSize: 28,
          bold: true,
          color: '#0F172A',
          align: 'left',
          vAlign: 'middle',
          shapeGeom: 'rect',
          hasText: true,
          isNew: true,
          modified: true,
        },
        {
          kind: 'text',
          id: bId,
          text: '여기에 내용을 입력하세요.',
          paragraphs: [
            { text: '여기에 내용을 입력하세요.', align: 'left', fontSizePt: 18, bold: false, italic: false, color: '#334155' },
          ],
          x: 8,
          y: 30,
          w: 84,
          h: 44,
          rotation: 0,
          fontSize: 18,
          bold: false,
          color: '#334155',
          align: 'left',
          vAlign: 'top',
          shapeGeom: 'rect',
          hasText: true,
          isNew: true,
          modified: true,
        },
      ],
      deletedSpIds: [],
    };
    const insertPos = activeIdx + 1;
    setSlides((prev) => [...prev.slice(0, insertPos), newSlide, ...prev.slice(insertPos)]);
    setActiveIdx(insertPos);
    setSelectedId(tId);
    onDirtyChange(true);
  };

  const handleDuplicateSlide = () => {
    if (!activeSlide) return;
    const stamp = Date.now();
    const copy: PptSlideModel = {
      ...activeSlide,
      id: `dup-slide-${stamp}`,
      originalSlidePath: undefined,
      sourceSlidePath: activeSlide.originalSlidePath ?? activeSlide.sourceSlidePath,
      masterElements: activeSlide.masterElements.map((m, i) => ({ ...m, id: `${m.id}-dm-${i}` })),
      elements: activeSlide.elements.map((e, i) => ({ ...e, id: `${e.id}-d-${stamp}-${i}` })),
      deletedSpIds: [...activeSlide.deletedSpIds],
    };
    const insertPos = activeIdx + 1;
    setSlides((prev) => [...prev.slice(0, insertPos), copy, ...prev.slice(insertPos)]);
    setActiveIdx(insertPos);
    setSelectedId(null);
    onDirtyChange(true);
  };

  const handleDeleteSlide = () => {
    if (slides.length <= 1) return;
    const nextSlides = slides.filter((_, i) => i !== activeIdx);
    const nextIdx = Math.max(0, Math.min(activeIdx, nextSlides.length - 1));
    setSlides(nextSlides);
    setActiveIdx(nextIdx);
    setSelectedId(null);
    onDirtyChange(true);
  };

  const nudgeSelected = (dx: number, dy: number) => {
    if (!selectedEl || selectedEl.kind === 'table') return;
    const nextX = Math.max(-5, Math.min(98 - selectedEl.w, selectedEl.x + dx));
    const nextY = Math.max(-5, Math.min(98 - selectedEl.h, selectedEl.y + dy));
    if (selectedEl.kind === 'text') updateSelectedText({ x: nextX, y: nextY }, true);
    if (selectedEl.kind === 'image') updateSelectedImage({ x: nextX, y: nextY }, true);
  };

  const resizeSelected = (dw: number, dh: number) => {
    if (!selectedEl || selectedEl.kind === 'table') return;
    const nextW = Math.max(6, Math.min(100, selectedEl.w + dw));
    const nextH = Math.max(4, Math.min(100, selectedEl.h + dh));
    if (selectedEl.kind === 'text') updateSelectedText({ w: nextW, h: nextH }, true);
    if (selectedEl.kind === 'image') updateSelectedImage({ w: nextW, h: nextH }, true);
  };

  if (loading) {
    return <div className="py-20 text-center text-sm text-slate-500">PowerPoint 슬라이드 분석 중...</div>;
  }

  if (error || !activeSlide) {
    return (
      <div className="p-6 text-center text-rose-600">
        <p className="font-semibold">PowerPoint 파일을 열 수 없습니다</p>
        <p className="mt-1 text-sm text-slate-500">{error}</p>
      </div>
    );
  }

  // True 1:1 PowerPoint 96-DPI virtual canvas scaled cleanly via transform (zero font clamping, zero WebView font boosting!)
  const slideWidthPx = Math.max(480, Math.round(slideWidthPt * PT_TO_PX));
  const slideHeightPx = Math.max(270, Math.round(slideWidthPx / aspectRatio));
  const fitScale = baseStageWidth / slideWidthPx;
  const stageScale = fitScale * zoom;
  const renderedWidth = Math.round(slideWidthPx * stageScale);
  const renderedHeight = Math.round(slideHeightPx * stageScale);

  const renderElement = (el: PptElement, isInteractive: boolean, zIdx: number) => {
    const isSelected = isInteractive && el.id === selectedId;
    const baseStyle: React.CSSProperties = {
      position: 'absolute',
      left: `${el.x}%`,
      top: `${el.y}%`,
      width: `${el.w}%`,
      height: `${el.h}%`,
      zIndex: isSelected ? 500 : zIdx,
      transform: 'rotation' in el && el.rotation ? `rotate(${el.rotation}deg)` : undefined,
      transformOrigin: 'center center',
    };

    if (el.kind === 'image') {
      return (
        <div
          key={el.id}
          onClick={
            isInteractive
              ? (e) => {
                  e.stopPropagation();
                  setSelectedId(el.id);
                }
              : undefined
          }
          style={baseStyle}
          className={`${isInteractive ? 'cursor-pointer' : 'pointer-events-none'} ${
            isSelected ? 'ring-4 ring-blue-500 ring-offset-2' : isInteractive ? 'hover:ring-2 hover:ring-blue-400/70' : ''
          }`}
        >
          <img
            src={el.src}
            alt="슬라이드 이미지"
            className="h-full w-full object-fill select-none"
            draggable={false}
          />
        </div>
      );
    }

    if (el.kind === 'table') {
      return (
        <PptTableBox
          key={el.id}
          el={el}
          baseStyle={baseStyle}
          isInteractive={isInteractive}
          isSelected={isSelected}
          showSearch={showSearch}
          searchQuery={searchQuery}
          onSelect={() => setSelectedId(el.id)}
        />
      );
    }

    return (
      <PptTextBox
        key={el.id}
        el={el}
        baseStyle={baseStyle}
        isInteractive={isInteractive}
        isSelected={isSelected}
        showSearch={showSearch}
        searchQuery={searchQuery}
        onSelect={() => setSelectedId(el.id)}
      />
    );
  };

  const getSlideLabel = (slide: PptSlideModel, idx: number): string => {
    const firstTxt = slide.elements.find((e): e is PptTextElement => e.kind === 'text' && e.hasText);
    return firstTxt?.text.split('\n')[0]?.trim() || `슬라이드 ${idx + 1}`;
  };

  return (
    <div className="flex h-full flex-col bg-slate-200/80">
      {/* Hidden image inputs */}
      <input
        ref={addImageInputRef}
        type="file"
        accept="image/png,image/jpeg,image/gif"
        className="hidden"
        onChange={handleAddImage}
      />
      <input
        ref={replaceImageInputRef}
        type="file"
        accept="image/png,image/jpeg,image/gif"
        className="hidden"
        onChange={handleReplaceImage}
      />

      {/* Top Pinned Search + Slide Action + Zoom Toolbar */}
      <div className="border-b border-slate-200 bg-white px-2 py-1.5 shadow-2xs">
        <div className="flex items-center gap-1.5 text-xs">
          {/* Pinned Search Button */}
          <button
            type="button"
            title="전체 슬라이드 단어 검색"
            onClick={() => {
              setShowSearch((prev) => {
                const next = !prev;
                if (next) setTimeout(() => searchInputRef.current?.focus(), 40);
                else {
                  setShowReplace(false);
                  setSearchQuery('');
                }
                return next;
              });
            }}
            className={`flex h-8 shrink-0 items-center gap-1 rounded-lg px-2.5 text-xs font-bold shadow-2xs transition ${
              showSearch
                ? 'bg-orange-600 text-white'
                : 'bg-orange-50 text-orange-700 ring-1 ring-orange-200 hover:bg-orange-100'
            }`}
          >
            <Search className="h-3.5 w-3.5" /> 검색
          </button>

          <div className="h-5 w-px shrink-0 bg-slate-200" />

          <div className="no-scrollbar flex flex-1 items-center gap-1.5 overflow-x-auto">
            {/* Zoom controls (50% ~ 300% + Fit + Pinch) using clear - / + icons */}
            <button
              type="button"
              title="축소 (최소 50%)"
              onClick={() => setZoom((z) => Math.max(MIN_ZOOM, Math.round((z - 0.25) * 100) / 100))}
              className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-slate-100 text-slate-700 hover:bg-slate-200"
            >
              <Minus className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              title="화면 맞춤 (100%)"
              onClick={() => setZoom(1)}
              className="h-8 shrink-0 rounded-lg bg-slate-100 px-2 font-bold text-slate-700"
            >
              {Math.round(zoom * 100)}%
            </button>
            <button
              type="button"
              title="확대 (최대 300%)"
              onClick={() => setZoom((z) => Math.min(MAX_ZOOM, Math.round((z + 0.25) * 100) / 100))}
              className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-slate-100 text-slate-700 hover:bg-slate-200"
            >
              <Plus className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              title="화면 맞춤"
              onClick={() => setZoom(1)}
              className="flex h-8 shrink-0 items-center gap-1 rounded-lg bg-slate-100 px-2 font-semibold text-slate-700 hover:bg-slate-200"
            >
              <Maximize2 className="h-3.5 w-3.5" /> 맞춤
            </button>

          <div className="mx-0.5 h-5 w-px shrink-0 bg-slate-200" />

          <button
            type="button"
            onClick={handleAddTextBox}
            className="flex h-8 shrink-0 items-center gap-1 rounded-lg bg-orange-600 px-2.5 font-medium text-white hover:bg-orange-700"
          >
            <Type className="h-3.5 w-3.5" /> 텍스트
          </button>
          <button
            type="button"
            onClick={() => addImageInputRef.current?.click()}
            className="flex h-8 shrink-0 items-center gap-1 rounded-lg bg-slate-100 px-2.5 font-medium text-slate-700 hover:bg-slate-200"
          >
            <ImagePlus className="h-3.5 w-3.5" /> 이미지
          </button>
          <button
            type="button"
            onClick={() => setShowElementsList((v) => !v)}
            className={`flex h-8 shrink-0 items-center gap-1 rounded-lg px-2.5 font-medium ${
              showElementsList
                ? 'bg-slate-800 text-white'
                : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
            }`}
          >
            <Layers className="h-3.5 w-3.5" /> 요소 ({activeSlide.elements.length})
          </button>
          <button
            type="button"
            onClick={() => setShowBgPicker((v) => !v)}
            className="flex h-8 shrink-0 items-center gap-1 rounded-lg bg-slate-100 px-2.5 font-medium text-slate-700 hover:bg-slate-200"
          >
            <PaintBucket className="h-3.5 w-3.5" /> 배경
          </button>

          <div className="mx-0.5 h-5 w-px shrink-0 bg-slate-200" />

          <button
            type="button"
            onClick={handleAddSlide}
            className="flex h-8 shrink-0 items-center gap-1 rounded-lg bg-slate-100 px-2.5 font-medium text-slate-700 hover:bg-slate-200"
          >
            <Plus className="h-3.5 w-3.5" /> 슬라이드
          </button>
          <button
            type="button"
            onClick={handleDuplicateSlide}
            className="flex h-8 shrink-0 items-center gap-1 rounded-lg bg-slate-100 px-2.5 font-medium text-slate-700 hover:bg-slate-200"
          >
            <Copy className="h-3.5 w-3.5" /> 복제
          </button>
            {slides.length > 1 && (
              <button
                type="button"
                onClick={handleDeleteSlide}
                className="flex h-8 shrink-0 items-center gap-1 rounded-lg bg-rose-50 px-2.5 font-medium text-rose-600 hover:bg-rose-100"
              >
                <Trash2 className="h-3.5 w-3.5" /> 삭제
              </button>
            )}
          </div>
        </div>

        {/* PPT All-Slides Search & Replace Bar */}
        {showSearch && (
          <div className="mt-1.5 space-y-1.5 border-t border-slate-100 pt-1.5">
            <div className="flex flex-wrap items-center gap-1.5">
              <div className="relative flex min-w-[150px] flex-1 items-center">
                <Search className="pointer-events-none absolute left-2.5 h-3.5 w-3.5 text-slate-400" />
                <input
                  ref={searchInputRef}
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      e.preventDefault();
                      jumpToMatch(e.shiftKey ? activeMatchIdx - 1 : activeMatchIdx + 1);
                    } else if (e.key === 'Escape') {
                      setShowSearch(false);
                      setSearchQuery('');
                    }
                  }}
                  placeholder="전체 슬라이드 텍스트·표 검색..."
                  className="h-8 w-full rounded-lg border border-slate-200 bg-slate-50 pr-2 pl-8 text-xs text-slate-900 outline-none focus:border-orange-500 focus:bg-white"
                />
              </div>

              <button
                type="button"
                onClick={() => setShowReplace((v) => !v)}
                className={`flex h-8 shrink-0 items-center gap-1 rounded-lg px-2 text-[11px] font-semibold ${
                  showReplace ? 'bg-slate-800 text-white' : 'bg-slate-100 text-slate-700'
                }`}
              >
                <Replace className="h-3 w-3" /> 바꾸기
              </button>

              <span className="shrink-0 text-[11px] font-semibold text-slate-600 tabular-nums">
                {searchQuery.trim()
                  ? searchMatches.length > 0
                    ? `${activeMatchIdx + 1} / ${searchMatches.length} (슬라이드 ${searchMatches[activeMatchIdx].slideIdx + 1})`
                    : '0건'
                  : ''}
              </span>

              <button
                type="button"
                disabled={searchMatches.length === 0}
                onClick={() => jumpToMatch(activeMatchIdx - 1)}
                className="flex h-8 w-7 shrink-0 items-center justify-center rounded-lg bg-slate-100 text-slate-700 disabled:opacity-40"
                title="이전 결과"
              >
                <ChevronUp className="h-4 w-4" />
              </button>
              <button
                type="button"
                disabled={searchMatches.length === 0}
                onClick={() => jumpToMatch(activeMatchIdx + 1)}
                className="flex h-8 w-7 shrink-0 items-center justify-center rounded-lg bg-slate-100 text-slate-700 disabled:opacity-40"
                title="다음 결과"
              >
                <ChevronDown className="h-4 w-4" />
              </button>
              <button
                type="button"
                onClick={() => {
                  setShowSearch(false);
                  setShowReplace(false);
                  setSearchQuery('');
                }}
                className="flex h-8 w-7 shrink-0 items-center justify-center rounded-lg text-slate-500 hover:bg-slate-100"
                title="검색 닫기"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            {showReplace && (
              <div className="flex items-center gap-1.5">
                <input
                  type="text"
                  value={replaceText}
                  onChange={(e) => setReplaceText(e.target.value)}
                  placeholder="바꿀 단어 입력..."
                  className="h-8 flex-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 text-xs text-slate-900 outline-none focus:border-orange-500 focus:bg-white"
                />
                <button
                  type="button"
                  disabled={searchMatches.length === 0}
                  onClick={handleReplaceCurrent}
                  className="h-8 shrink-0 rounded-lg bg-orange-600 px-2.5 text-[11px] font-bold text-white disabled:opacity-40"
                >
                  바꾸기
                </button>
                <button
                  type="button"
                  disabled={searchMatches.length === 0}
                  onClick={handleReplaceAll}
                  className="h-8 shrink-0 rounded-lg bg-slate-800 px-2.5 text-[11px] font-bold text-white disabled:opacity-40"
                >
                  모두 바꾸기
                </button>
              </div>
            )}
          </div>
        )}

        {showBgPicker && (
          <div className="mt-1.5 flex items-center gap-2 border-t border-slate-100 pt-1.5">
            <span className="text-xs text-slate-500">슬라이드 배경:</span>
            {SLIDE_BG_SWATCHES.map((hex) => (
              <button
                key={hex}
                type="button"
                onClick={() => {
                  updateActiveSlide((s) => ({
                    ...s,
                    background: hex,
                    backgroundImage: undefined,
                    backgroundModified: true,
                  }));
                  setShowBgPicker(false);
                }}
                className="h-6 w-6 rounded-full border border-slate-300"
                style={{ backgroundColor: hex }}
              />
            ))}
          </div>
        )}

        {/* Quick Elements Picker Drawer (great when elements are layered on mobile) */}
        {showElementsList && (
          <div className="mt-1.5 max-h-40 overflow-y-auto border-t border-slate-100 pt-1.5">
            <div className="flex flex-wrap gap-1.5">
              {activeSlide.elements.map((el, idx) => {
                const isSel = el.id === selectedId;
                const label =
                  el.kind === 'text'
                    ? el.hasText
                      ? el.text.replace(/\s+/g, ' ').slice(0, 22)
                      : `도형 #${idx + 1}`
                    : el.kind === 'image'
                      ? `이미지 #${idx + 1}`
                      : `표 (${el.rows.length}행)`;
                return (
                  <button
                    key={el.id}
                    type="button"
                    onClick={() => {
                      setSelectedId(el.id);
                      setShowElementsList(false);
                    }}
                    className={`inline-flex items-center gap-1 rounded-lg px-2.5 py-1 text-[11px] font-medium transition ${
                      isSel
                        ? 'bg-orange-600 text-white'
                        : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                    }`}
                  >
                    {el.kind === 'text' && <Type className="h-3 w-3 shrink-0" />}
                    {el.kind === 'image' && <ImageIcon className="h-3 w-3 shrink-0" />}
                    {el.kind === 'table' && <TableIcon className="h-3 w-3 shrink-0" />}
                    <span className="max-w-[150px] truncate">{label}</span>
                  </button>
                );
              })}
            </div>
          </div>
        )}
      </div>

      {/* Main Scrollable Slide Stage + Selected Element Inspector */}
      <div ref={viewportWrapRef} className="flex-1 overflow-y-auto px-2 py-3 sm:px-5">
        {/* 2D Scrollable Pinch-to-Zoom Slide Container */}
        <div
          ref={stageScrollRef}
          className="mx-auto max-h-[62vh] max-w-[860px] overflow-auto rounded-lg pb-1"
        >
          {/* Exact-sized sizer wrapper prevents dead whitespace when zooming */}
          <div
            style={{
              width: `${renderedWidth}px`,
              height: `${renderedHeight}px`,
            }}
            className="relative mx-auto overflow-hidden rounded-lg border border-slate-300 shadow-md"
          >
            {/* 1:1 96-DPI virtual PowerPoint stage scaled smoothly by stageScale */}
            <div
              ref={slideStageRef}
              onClick={() => setSelectedId(null)}
              style={{
                width: `${slideWidthPx}px`,
                height: `${slideHeightPx}px`,
                transform: `scale(${stageScale})`,
                transformOrigin: 'top left',
                backgroundColor: activeSlide.background,
                backgroundImage: activeSlide.backgroundImage
                  ? `url("${activeSlide.backgroundImage}")`
                  : undefined,
                backgroundSize: 'cover',
                backgroundPosition: 'center',
                WebkitTextSizeAdjust: 'none',
                textSizeAdjust: 'none',
              }}
              className="relative overflow-hidden"
            >
              {/* 1. Master / Layout decorative background layer */}
              {activeSlide.masterElements.map((mEl, i) => renderElement(mEl, false, i + 1))}

              {/* 2. Editable slide elements in exact XML Z-order */}
              {activeSlide.elements.map((el, i) => renderElement(el, true, 100 + i))}
            </div>

            <div className="pointer-events-none absolute right-2 bottom-1.5 z-[600] rounded bg-black/50 px-1.5 py-0.5 text-[10px] font-semibold text-white">
              {activeIdx + 1} / {slides.length}
            </div>
          </div>
        </div>

        {/* Context Inspector for Selected Element */}
        <div className="mx-auto mt-2 max-w-[840px]">
          {selectedEl?.kind === 'text' && (
            <div className="rounded-xl border border-orange-200 bg-white p-3 shadow-xs">
              <div className="mb-2 flex items-center justify-between">
                <span className="text-xs font-bold text-orange-700">텍스트 상자 편집</span>
                <button
                  type="button"
                  onClick={handleDeleteSelected}
                  className="flex items-center gap-1 rounded-md bg-rose-50 px-2 py-1 text-xs font-medium text-rose-600 hover:bg-rose-100"
                >
                  <Trash2 className="h-3.5 w-3.5" /> 삭제
                </button>
              </div>

              <textarea
                rows={3}
                value={selectedEl.text}
                onChange={(e) => updateSelectedText({ text: e.target.value })}
                placeholder="슬라이드 텍스트를 수정하세요..."
                className="w-full rounded-lg border border-slate-200 bg-slate-50 p-2.5 text-sm text-slate-900 outline-none focus:border-orange-500 focus:bg-white"
              />

              <div className="mt-2.5 flex flex-wrap items-center gap-2 text-xs">
                <div className="flex items-center rounded-lg border border-slate-200 bg-slate-50">
                  <button
                    type="button"
                    onClick={() => updateSelectedText({ fontSize: Math.max(8, selectedEl.fontSize - 2) })}
                    className="p-1.5 text-slate-700 hover:bg-slate-200"
                  >
                    <Minus className="h-3.5 w-3.5" />
                  </button>
                  <span className="min-w-[42px] text-center font-semibold">{selectedEl.fontSize}pt</span>
                  <button
                    type="button"
                    onClick={() => updateSelectedText({ fontSize: Math.min(84, selectedEl.fontSize + 2) })}
                    className="p-1.5 text-slate-700 hover:bg-slate-200"
                  >
                    <Plus className="h-3.5 w-3.5" />
                  </button>
                </div>

                <button
                  type="button"
                  onClick={() => updateSelectedText({ bold: !selectedEl.bold })}
                  className={`flex h-8 w-8 items-center justify-center rounded-lg border ${
                    selectedEl.bold
                      ? 'border-orange-600 bg-orange-600 text-white'
                      : 'border-slate-200 bg-white text-slate-700'
                  }`}
                >
                  <Bold className="h-3.5 w-3.5" />
                </button>

                <div className="flex items-center overflow-hidden rounded-lg border border-slate-200">
                  {(['left', 'center', 'right'] as const).map((al) => (
                    <button
                      key={al}
                      type="button"
                      onClick={() => updateSelectedText({ align: al })}
                      className={`p-1.5 ${
                        selectedEl.align === al
                          ? 'bg-orange-100 text-orange-700'
                          : 'bg-white text-slate-600'
                      }`}
                    >
                      {al === 'left' && <AlignLeft className="h-3.5 w-3.5" />}
                      {al === 'center' && <AlignCenter className="h-3.5 w-3.5" />}
                      {al === 'right' && <AlignRight className="h-3.5 w-3.5" />}
                    </button>
                  ))}
                </div>

                <div className="flex items-center gap-1">
                  {TEXT_COLOR_SWATCHES.map((hex) => (
                    <button
                      key={hex}
                      type="button"
                      onClick={() => updateSelectedText({ color: hex })}
                      className={`h-6 w-6 rounded-full border ${
                        selectedEl.color.toUpperCase() === hex
                          ? 'ring-2 ring-orange-500 ring-offset-1'
                          : 'border-slate-300'
                      }`}
                      style={{ backgroundColor: hex }}
                    />
                  ))}
                </div>

                <div className="ml-auto flex items-center gap-1">
                  <button
                    type="button"
                    title="왼쪽으로 이동"
                    onClick={() => nudgeSelected(-2, 0)}
                    className="rounded border border-slate-200 p-1 hover:bg-slate-100"
                  >
                    <ArrowLeft className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    title="위로 이동"
                    onClick={() => nudgeSelected(0, -2)}
                    className="rounded border border-slate-200 p-1 hover:bg-slate-100"
                  >
                    <ArrowUp className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    title="아래로 이동"
                    onClick={() => nudgeSelected(0, 2)}
                    className="rounded border border-slate-200 p-1 hover:bg-slate-100"
                  >
                    <ArrowDown className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    title="오른쪽으로 이동"
                    onClick={() => nudgeSelected(2, 0)}
                    className="rounded border border-slate-200 p-1 hover:bg-slate-100"
                  >
                    <ArrowRight className="h-3.5 w-3.5" />
                  </button>
                </div>
              </div>
            </div>
          )}

          {selectedEl?.kind === 'image' && (
            <div className="rounded-xl border border-blue-200 bg-white p-3 shadow-xs">
              <div className="mb-2.5 flex items-center justify-between">
                <span className="flex items-center gap-1.5 text-xs font-bold text-blue-700">
                  <ImageIcon className="h-4 w-4" /> 이미지 편집
                </span>
                <button
                  type="button"
                  onClick={handleDeleteSelected}
                  className="flex items-center gap-1 rounded-md bg-rose-50 px-2 py-1 text-xs font-medium text-rose-600 hover:bg-rose-100"
                >
                  <Trash2 className="h-3.5 w-3.5" /> 이미지 삭제
                </button>
              </div>

              <div className="flex flex-wrap items-center gap-2 text-xs">
                <button
                  type="button"
                  onClick={() => replaceImageInputRef.current?.click()}
                  className="flex items-center gap-1.5 rounded-lg bg-blue-600 px-3 py-2 font-bold text-white shadow-xs hover:bg-blue-700"
                >
                  <RefreshCw className="h-3.5 w-3.5" /> 다른 이미지로 교체
                </button>

                <div className="flex items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-1.5 py-1">
                  <span className="text-[11px] text-slate-500">크기</span>
                  <button
                    type="button"
                    onClick={() => resizeSelected(-4, -4)}
                    className="rounded p-1 hover:bg-slate-200"
                  >
                    <Minus className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => resizeSelected(4, 4)}
                    className="rounded p-1 hover:bg-slate-200"
                  >
                    <Plus className="h-3.5 w-3.5" />
                  </button>
                </div>

                <div className="ml-auto flex items-center gap-1">
                  <span className="text-[11px] text-slate-400">위치:</span>
                  <button
                    type="button"
                    onClick={() => nudgeSelected(-2, 0)}
                    className="rounded border border-slate-200 p-1.5 hover:bg-slate-100"
                  >
                    <ArrowLeft className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => nudgeSelected(0, -2)}
                    className="rounded border border-slate-200 p-1.5 hover:bg-slate-100"
                  >
                    <ArrowUp className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => nudgeSelected(0, 2)}
                    className="rounded border border-slate-200 p-1.5 hover:bg-slate-100"
                  >
                    <ArrowDown className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => nudgeSelected(2, 0)}
                    className="rounded border border-slate-200 p-1.5 hover:bg-slate-100"
                  >
                    <ArrowRight className="h-3.5 w-3.5" />
                  </button>
                </div>
              </div>
            </div>
          )}

          {selectedEl?.kind === 'table' && (
            <div className="rounded-xl border border-emerald-200 bg-white p-3 shadow-xs">
              <div className="mb-2 flex items-center justify-between">
                <span className="flex items-center gap-1.5 text-xs font-bold text-emerald-700">
                  <TableIcon className="h-4 w-4" /> 표 내용 편집 ({selectedEl.rows.length}행)
                </span>
                <button
                  type="button"
                  onClick={handleDeleteSelected}
                  className="flex items-center gap-1 rounded-md bg-rose-50 px-2 py-1 text-xs font-medium text-rose-600 hover:bg-rose-100"
                >
                  <Trash2 className="h-3.5 w-3.5" /> 표 삭제
                </button>
              </div>
              <div className="max-h-48 overflow-auto">
                <table className="w-full border-collapse text-xs">
                  <tbody>
                    {(selectedEl as PptTableElement).rows.map((row, ri) => (
                      <tr key={ri}>
                        {row.map((cell, ci) => (
                          <td key={ci} className="border border-slate-200 p-1">
                            <input
                              type="text"
                              value={cell.text}
                              onChange={(e) => updateTableCell(selectedEl.id, ri, ci, e.target.value)}
                              className="w-full min-w-[60px] rounded px-1.5 py-1 outline-none focus:bg-emerald-50"
                            />
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {!selectedEl && (
            <div className="rounded-xl border border-dashed border-slate-300 bg-white/80 px-4 py-2.5 text-center text-xs text-slate-500">
              슬라이드 위의 <b>텍스트 · 이미지 · 표</b>를 탭하거나 상단 <b>요소</b> 버튼을 눌러 바로 수정하세요. (확대 버튼으로 크게 볼 수 있습니다)
            </div>
          )}
        </div>
      </div>

      {/* Bottom Slide Thumbnail Strip */}
      <div className="safe-bottom border-t border-slate-200 bg-white px-2.5 py-2">
        <div className="no-scrollbar flex items-center gap-2 overflow-x-auto">
          {slides.map((s, idx) => (
            <button
              key={s.id}
              type="button"
              onClick={() => {
                setActiveIdx(idx);
                setSelectedId(null);
              }}
              style={{ backgroundColor: s.background }}
              className={`relative flex h-14 w-24 shrink-0 flex-col justify-between overflow-hidden rounded-lg border p-1.5 text-left transition ${
                idx === activeIdx
                  ? 'border-orange-600 ring-2 ring-orange-500/40'
                  : 'border-slate-300 opacity-80 hover:opacity-100'
              }`}
            >
              <span className="truncate text-[10px] font-semibold text-slate-700">
                {getSlideLabel(s, idx)}
              </span>
              <span className="self-end rounded bg-black/55 px-1 text-[9px] font-bold text-white">
                {idx + 1}
              </span>
            </button>
          ))}
        </div>
      </div>
    </div>
  );
});
