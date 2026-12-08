import { forwardRef, useEffect, useImperativeHandle, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDown,
  ArrowLeft,
  ArrowRight,
  ArrowUp,
  Bold,
  Copy,
  ImagePlus,
  Minus,
  PaintBucket,
  Plus,
  Trash2,
  Type,
} from 'lucide-react';
import {
  PptxSession,
  type PptSlideModel,
  type PptTextElement,
} from '../engines/pptxEngine';
import type { EditorHandle } from '../types/document';

interface PptEditorProps {
  data: Uint8Array;
  onDirtyChange: (dirty: boolean) => void;
}

const SLIDE_BG_SWATCHES = ['#FFFFFF', '#F8FAFC', '#EFF6FF', '#FEFCE8', '#0F172A', '#1E293B'];
const TEXT_COLOR_SWATCHES = ['#0F172A', '#FFFFFF', '#1E40AF', '#DC2626', '#047857', '#D97706'];

export const PptEditor = forwardRef<EditorHandle, PptEditorProps>(function PptEditor(
  { data, onDirtyChange },
  ref,
) {
  const sessionRef = useRef<PptxSession | null>(null);
  const imageInputRef = useRef<HTMLInputElement>(null);
  const [slides, setSlides] = useState<PptSlideModel[]>([]);
  const [aspectRatio, setAspectRatio] = useState(16 / 9);
  const [activeIdx, setActiveIdx] = useState(0);
  const [selectedTextId, setSelectedTextId] = useState<string | null>(null);
  const [showBgPicker, setShowBgPicker] = useState(false);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);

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
          setSlides(deck.slides);
          setActiveIdx(0);
          setSelectedTextId(deck.slides[0]?.texts[0]?.id ?? null);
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
  const selectedText = activeSlide?.texts.find((t) => t.id === selectedTextId) ?? null;

  const updateActiveSlide = (updater: (slide: PptSlideModel) => PptSlideModel) => {
    setSlides((prev) => prev.map((s, idx) => (idx === activeIdx ? updater(s) : s)));
    onDirtyChange(true);
  };

  const updateSelectedText = (patch: Partial<PptTextElement>) => {
    if (!selectedTextId) return;
    updateActiveSlide((slide) => ({
      ...slide,
      texts: slide.texts.map((t) =>
        t.id === selectedTextId ? { ...t, ...patch, modified: true } : t,
      ),
    }));
  };

  const handleAddTextBox = () => {
    const newId = `new-txt-${Date.now()}`;
    const newBox: PptTextElement = {
      id: newId,
      text: '새 텍스트를 입력하세요',
      x: 12,
      y: 38,
      w: 76,
      h: 18,
      fontSize: 20,
      bold: false,
      color: activeSlide?.background === '#0F172A' || activeSlide?.background === '#1E293B' ? '#FFFFFF' : '#0F172A',
      align: 'left',
      isNew: true,
      modified: true,
    };
    updateActiveSlide((slide) => ({
      ...slide,
      texts: [...slide.texts, newBox],
    }));
    setSelectedTextId(newId);
  };

  const handleDeleteSelectedText = () => {
    if (!selectedText) return;
    updateActiveSlide((slide) => ({
      ...slide,
      texts: slide.texts.filter((t) => t.id !== selectedText.id),
      deletedSpIds: selectedText.originalSpId
        ? [...slide.deletedSpIds, selectedText.originalSpId]
        : slide.deletedSpIds,
    }));
    setSelectedTextId(null);
  };

  const handleInsertImage = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        updateActiveSlide((slide) => ({
          ...slide,
          images: [
            ...slide.images,
            {
              id: `new-img-${Date.now()}`,
              src: reader.result as string,
              x: 25,
              y: 25,
              w: 48,
              h: 48,
              isNew: true,
            },
          ],
        }));
      }
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  const handleAddSlide = () => {
    const newSlide: PptSlideModel = {
      id: `new-slide-${Date.now()}`,
      background: '#FFFFFF',
      backgroundModified: true,
      texts: [
        {
          id: `new-title-${Date.now()}`,
          text: '새 슬라이드 제목',
          x: 8,
          y: 12,
          w: 84,
          h: 16,
          fontSize: 26,
          bold: true,
          color: '#0F172A',
          align: 'left',
          isNew: true,
          modified: true,
        },
        {
          id: `new-body-${Date.now() + 1}`,
          text: '여기에 내용을 입력하세요.',
          x: 8,
          y: 34,
          w: 84,
          h: 40,
          fontSize: 18,
          bold: false,
          color: '#334155',
          align: 'left',
          isNew: true,
          modified: true,
        },
      ],
      images: [],
      deletedSpIds: [],
    };
    const insertPos = activeIdx + 1;
    setSlides((prev) => [...prev.slice(0, insertPos), newSlide, ...prev.slice(insertPos)]);
    setActiveIdx(insertPos);
    setSelectedTextId(newSlide.texts[0].id);
    onDirtyChange(true);
  };

  const handleDuplicateSlide = () => {
    if (!activeSlide) return;
    const copy: PptSlideModel = {
      ...activeSlide,
      id: `dup-slide-${Date.now()}`,
      originalSlidePath: undefined,
      sourceSlidePath: activeSlide.originalSlidePath ?? activeSlide.sourceSlidePath,
      texts: activeSlide.texts.map((t) => ({ ...t, id: `${t.id}-dup-${Date.now()}` })),
      images: activeSlide.images.map((im) => ({ ...im, id: `${im.id}-dup-${Date.now()}` })),
      deletedSpIds: [...activeSlide.deletedSpIds],
    };
    const insertPos = activeIdx + 1;
    setSlides((prev) => [...prev.slice(0, insertPos), copy, ...prev.slice(insertPos)]);
    setActiveIdx(insertPos);
    setSelectedTextId(copy.texts[0]?.id ?? null);
    onDirtyChange(true);
  };

  const handleDeleteSlide = () => {
    if (slides.length <= 1) return;
    const nextSlides = slides.filter((_, i) => i !== activeIdx);
    const nextIdx = Math.max(0, Math.min(activeIdx, nextSlides.length - 1));
    setSlides(nextSlides);
    setActiveIdx(nextIdx);
    setSelectedTextId(nextSlides[nextIdx]?.texts[0]?.id ?? null);
    onDirtyChange(true);
  };

  const nudgeSelected = (dx: number, dy: number) => {
    if (!selectedText) return;
    updateSelectedText({
      x: Math.max(0, Math.min(95 - selectedText.w, selectedText.x + dx)),
      y: Math.max(0, Math.min(95 - selectedText.h, selectedText.y + dy)),
    });
  };

  if (loading) {
    return <div className="py-20 text-center text-sm text-slate-500">PowerPoint 슬라이드 불러오는 중...</div>;
  }

  if (error || !activeSlide) {
    return (
      <div className="p-6 text-center text-rose-600">
        <p className="font-semibold">PowerPoint 파일을 열 수 없습니다</p>
        <p className="mt-1 text-sm text-slate-500">{error}</p>
      </div>
    );
  }

  return (
    <div className="flex h-full flex-col bg-slate-100">
      {/* Slide Action Toolbar */}
      <div className="border-b border-slate-200 bg-white px-2 py-1.5">
        <div className="no-scrollbar flex items-center gap-1.5 overflow-x-auto text-xs">
          <button
            type="button"
            onClick={handleAddTextBox}
            className="flex h-8 shrink-0 items-center gap-1 rounded-lg bg-orange-600 px-2.5 font-medium text-white hover:bg-orange-700"
          >
            <Type className="h-3.5 w-3.5" /> 텍스트 추가
          </button>
          <button
            type="button"
            onClick={() => imageInputRef.current?.click()}
            className="flex h-8 shrink-0 items-center gap-1 rounded-lg bg-slate-100 px-2.5 font-medium text-slate-700 hover:bg-slate-200"
          >
            <ImagePlus className="h-3.5 w-3.5" /> 이미지
          </button>
          <input
            ref={imageInputRef}
            type="file"
            accept="image/png,image/jpeg,image/gif"
            className="hidden"
            onChange={handleInsertImage}
          />
          <button
            type="button"
            onClick={() => setShowBgPicker((v) => !v)}
            className="flex h-8 shrink-0 items-center gap-1 rounded-lg bg-slate-100 px-2.5 font-medium text-slate-700 hover:bg-slate-200"
          >
            <PaintBucket className="h-3.5 w-3.5" /> 배경색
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

        {showBgPicker && (
          <div className="mt-1.5 flex items-center gap-2 border-t border-slate-100 pt-1.5">
            <span className="text-xs text-slate-500">슬라이드 배경:</span>
            {SLIDE_BG_SWATCHES.map((hex) => (
              <button
                key={hex}
                type="button"
                onClick={() => {
                  updateActiveSlide((s) => ({ ...s, background: hex, backgroundModified: true }));
                  setShowBgPicker(false);
                }}
                className="h-6 w-6 rounded-full border border-slate-300"
                style={{ backgroundColor: hex }}
              />
            ))}
          </div>
        )}
      </div>

      {/* Main Slide Preview + Mobile Text Editor Panel */}
      <div className="flex-1 overflow-y-auto px-3 py-3 sm:px-6">
        {/* Visual Slide Canvas */}
        <div className="mx-auto max-w-3xl">
          <div
            onClick={() => setSelectedTextId(null)}
            style={{
              aspectRatio: String(aspectRatio),
              backgroundColor: activeSlide.background,
            }}
            className="relative w-full overflow-hidden rounded-xl border border-slate-300 shadow-md"
          >
            {activeSlide.images.map((img) => (
              <img
                key={img.id}
                src={img.src}
                alt="슬라이드 이미지"
                style={{
                  left: `${img.x}%`,
                  top: `${img.y}%`,
                  width: `${img.w}%`,
                  height: `${img.h}%`,
                }}
                className="pointer-events-none absolute object-contain"
              />
            ))}

            {activeSlide.texts.map((txt) => {
              const isSelected = txt.id === selectedTextId;
              // Responsive font scaling so text fits nicely inside mobile preview canvas
              const scaledFontPx = Math.max(10, Math.min(28, txt.fontSize * 0.65));
              return (
                <div
                  key={txt.id}
                  onClick={(e) => {
                    e.stopPropagation();
                    setSelectedTextId(txt.id);
                  }}
                  style={{
                    left: `${txt.x}%`,
                    top: `${txt.y}%`,
                    width: `${txt.w}%`,
                    minHeight: `${txt.h}%`,
                    color: txt.color,
                    fontWeight: txt.bold ? 700 : 400,
                    fontSize: `${scaledFontPx}px`,
                    textAlign: txt.align,
                  }}
                  className={`absolute cursor-pointer overflow-hidden whitespace-pre-wrap rounded px-1.5 py-0.5 leading-snug transition ${
                    isSelected
                      ? 'z-10 ring-2 ring-orange-500 ring-offset-1 bg-orange-500/5'
                      : 'hover:ring-1 hover:ring-orange-300'
                  }`}
                >
                  {txt.text || '(빈 텍스트)'}
                </div>
              );
            })}

            <div className="pointer-events-none absolute right-2 bottom-1.5 rounded bg-black/40 px-1.5 py-0.5 text-[10px] font-medium text-white">
              {activeIdx + 1} / {slides.length}
            </div>
          </div>

          {/* Mobile-friendly Inspector for Selected Text Box */}
          {selectedText ? (
            <div className="mt-3 rounded-xl border border-orange-200 bg-white p-3 shadow-xs">
              <div className="mb-2 flex items-center justify-between">
                <span className="text-xs font-bold text-orange-700">선택된 텍스트 상자 편집</span>
                <button
                  type="button"
                  onClick={handleDeleteSelectedText}
                  className="flex items-center gap-1 rounded-md bg-rose-50 px-2 py-1 text-xs font-medium text-rose-600 hover:bg-rose-100"
                >
                  <Trash2 className="h-3.5 w-3.5" /> 상자 삭제
                </button>
              </div>

              <textarea
                rows={3}
                value={selectedText.text}
                onChange={(e) => updateSelectedText({ text: e.target.value })}
                placeholder="슬라이드 텍스트를 수정하세요..."
                className="w-full rounded-lg border border-slate-200 bg-slate-50 p-2.5 text-sm text-slate-900 outline-none focus:border-orange-500 focus:bg-white"
              />

              {/* Style & Position Controls */}
              <div className="mt-2.5 flex flex-wrap items-center gap-2 text-xs">
                <div className="flex items-center rounded-lg border border-slate-200 bg-slate-50">
                  <button
                    type="button"
                    onClick={() => updateSelectedText({ fontSize: Math.max(10, selectedText.fontSize - 2) })}
                    className="p-1.5 text-slate-700 hover:bg-slate-200"
                  >
                    <Minus className="h-3.5 w-3.5" />
                  </button>
                  <span className="min-w-[42px] text-center font-semibold">{selectedText.fontSize}pt</span>
                  <button
                    type="button"
                    onClick={() => updateSelectedText({ fontSize: Math.min(72, selectedText.fontSize + 2) })}
                    className="p-1.5 text-slate-700 hover:bg-slate-200"
                  >
                    <Plus className="h-3.5 w-3.5" />
                  </button>
                </div>

                <button
                  type="button"
                  onClick={() => updateSelectedText({ bold: !selectedText.bold })}
                  className={`flex h-8 w-8 items-center justify-center rounded-lg border ${
                    selectedText.bold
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
                        selectedText.align === al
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
                        selectedText.color.toUpperCase() === hex
                          ? 'ring-2 ring-orange-500 ring-offset-1'
                          : 'border-slate-300'
                      }`}
                      style={{ backgroundColor: hex }}
                    />
                  ))}
                </div>

                {/* Position Nudger */}
                <div className="ml-auto flex items-center gap-1">
                  <span className="text-[11px] text-slate-400">위치:</span>
                  <button
                    type="button"
                    onClick={() => nudgeSelected(-3, 0)}
                    className="rounded border border-slate-200 p-1 hover:bg-slate-100"
                  >
                    <ArrowLeft className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => nudgeSelected(0, -3)}
                    className="rounded border border-slate-200 p-1 hover:bg-slate-100"
                  >
                    <ArrowUp className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => nudgeSelected(0, 3)}
                    className="rounded border border-slate-200 p-1 hover:bg-slate-100"
                  >
                    <ArrowDown className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => nudgeSelected(3, 0)}
                    className="rounded border border-slate-200 p-1 hover:bg-slate-100"
                  >
                    <ArrowRight className="h-3.5 w-3.5" />
                  </button>
                </div>
              </div>
            </div>
          ) : (
            <div className="mt-3 rounded-xl border border-dashed border-slate-300 bg-white/70 px-4 py-3 text-center text-xs text-slate-500">
              위 슬라이드에서 <b>텍스트 상자를 탭</b>하면 내용을 바로 수정할 수 있습니다.
            </div>
          )}
        </div>
      </div>

      {/* Bottom Slide Thumbnail Strip */}
      <div className="safe-bottom border-t border-slate-200 bg-white px-2.5 py-2">
        <div className="no-scrollbar flex items-center gap-2 overflow-x-auto">
          {slides.map((s, idx) => {
            const firstLine = s.texts[0]?.text.split('\n')[0] || `슬라이드 ${idx + 1}`;
            return (
              <button
                key={s.id}
                type="button"
                onClick={() => {
                  setActiveIdx(idx);
                  setSelectedTextId(s.texts[0]?.id ?? null);
                }}
                style={{ backgroundColor: s.background }}
                className={`relative flex h-14 w-24 shrink-0 flex-col justify-between overflow-hidden rounded-lg border p-1.5 text-left transition ${
                  idx === activeIdx
                    ? 'border-orange-600 ring-2 ring-orange-500/40'
                    : 'border-slate-300 opacity-80 hover:opacity-100'
                }`}
              >
                <span className="truncate text-[10px] font-semibold text-slate-700">{firstLine}</span>
                <span className="self-end rounded bg-black/50 px-1 text-[9px] font-bold text-white">
                  {idx + 1}
                </span>
              </button>
            );
          })}
        </div>
      </div>
    </div>
  );
});
