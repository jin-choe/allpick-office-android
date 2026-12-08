import { useEffect, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  ChevronLeft,
  ChevronRight,
  RotateCw,
  Search,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

interface PdfViewerProps {
  data: Uint8Array;
}

interface PdfPageCanvasProps {
  pdfDoc: pdfjsLib.PDFDocumentProxy;
  pageNumber: number;
  zoom: number;
  rotation: number;
  containerWidth: number;
  highlighted: boolean;
}

function PdfPageCanvas({
  pdfDoc,
  pageNumber,
  zoom,
  rotation,
  containerWidth,
  highlighted,
}: PdfPageCanvasProps) {
  const canvasRef = useRef<HTMLCanvasElement>(null);

  useEffect(() => {
    let cancelled = false;
    let renderTask: pdfjsLib.RenderTask | null = null;

    async function renderPage() {
      try {
        const canvas = canvasRef.current;
        if (!canvas) return;
        const page = await pdfDoc.getPage(pageNumber);
        if (cancelled) return;

        const baseViewport = page.getViewport({ scale: 1, rotation });
        const targetWidth = Math.max(260, containerWidth - 24);
        const fitScale = targetWidth / baseViewport.width;
        const cssScale = fitScale * zoom;
        const dpr = Math.min(window.devicePixelRatio || 1, 2.5);

        const viewport = page.getViewport({ scale: cssScale * dpr, rotation });
        canvas.width = Math.floor(viewport.width);
        canvas.height = Math.floor(viewport.height);
        canvas.style.width = `${Math.floor(viewport.width / dpr)}px`;
        canvas.style.height = `${Math.floor(viewport.height / dpr)}px`;

        const ctx = canvas.getContext('2d');
        if (!ctx) return;

        renderTask = page.render({ canvasContext: ctx, viewport });
        await renderTask.promise;
      } catch {
        // Ignore cancelled renders on rapid zoom or unmount
      }
    }

    renderPage();
    return () => {
      cancelled = true;
      renderTask?.cancel();
    };
  }, [pdfDoc, pageNumber, zoom, rotation, containerWidth]);

  return (
    <div
      id={`pdf-page-${pageNumber}`}
      className={`relative mx-auto w-fit overflow-hidden rounded-lg bg-white shadow-md transition ${
        highlighted ? 'ring-3 ring-rose-500' : 'ring-1 ring-slate-300'
      }`}
    >
      <canvas ref={canvasRef} className="block" />
      <div className="absolute right-2 bottom-2 rounded bg-slate-900/65 px-2 py-0.5 text-[11px] font-medium text-white">
        {pageNumber}
      </div>
    </div>
  );
}

export function PdfViewer({ data }: PdfViewerProps) {
  const scrollContainerRef = useRef<HTMLDivElement>(null);
  const [pdfDoc, setPdfDoc] = useState<pdfjsLib.PDFDocumentProxy | null>(null);
  const [numPages, setNumPages] = useState(0);
  const [currentPage, setCurrentPage] = useState(1);
  const [zoom, setZoom] = useState(1);
  const [rotation, setRotation] = useState(0);
  const [containerWidth, setContainerWidth] = useState(360);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);

  // Text search state
  const [showSearch, setShowSearch] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [matchedPages, setMatchedPages] = useState<number[]>([]);
  const [searching, setSearching] = useState(false);

  useEffect(() => {
    const el = scrollContainerRef.current;
    if (!el) return;
    const updateWidth = () => {
      setContainerWidth(Math.min(el.clientWidth || 360, 860));
    };
    updateWidth();
    const observer = new ResizeObserver(updateWidth);
    observer.observe(el);
    return () => observer.disconnect();
  }, []);

  useEffect(() => {
    let cancelled = false;
    let activeTask: pdfjsLib.PDFDocumentLoadingTask | null = null;

    async function loadPdf() {
      setLoading(true);
      setError(null);
      setMatchedPages([]);
      try {
        // Clone Uint8Array because pdf.js transfers buffer to worker
        const copy = new Uint8Array(data.byteLength);
        copy.set(data);
        activeTask = pdfjsLib.getDocument({ data: copy });
        const doc = await activeTask.promise;
        if (!cancelled) {
          setPdfDoc(doc);
          setNumPages(doc.numPages);
          setCurrentPage(1);
        }
      } catch (err) {
        if (!cancelled) {
          setError(err instanceof Error ? err.message : 'PDF 파일을 열 수 없습니다.');
        }
      } finally {
        if (!cancelled) setLoading(false);
      }
    }

    loadPdf();
    return () => {
      cancelled = true;
      activeTask?.destroy().catch(() => {});
    };
  }, [data]);

  const scrollToPage = (pageNum: number) => {
    const clamped = Math.max(1, Math.min(numPages, pageNum));
    setCurrentPage(clamped);
    const el = document.getElementById(`pdf-page-${clamped}`);
    el?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  };

  const handleSearch = async () => {
    if (!pdfDoc || !searchQuery.trim()) {
      setMatchedPages([]);
      return;
    }
    setSearching(true);
    const needle = searchQuery.trim().toLowerCase();
    const hits: number[] = [];
    for (let p = 1; p <= pdfDoc.numPages; p++) {
      const page = await pdfDoc.getPage(p);
      const textContent = await page.getTextContent();
      const pageText = textContent.items
        .map((item) => ('str' in item ? item.str : ''))
        .join(' ')
        .toLowerCase();
      if (pageText.includes(needle)) {
        hits.push(p);
      }
    }
    setMatchedPages(hits);
    setSearching(false);
    if (hits.length > 0) {
      scrollToPage(hits[0]);
    }
  };

  if (error) {
    return (
      <div className="p-6 text-center text-rose-600">
        <p className="font-semibold">PDF를 열 수 없습니다</p>
        <p className="mt-1 text-sm text-slate-500">{error}</p>
      </div>
    );
  }

  return (
    <div className="flex h-full flex-col bg-slate-200">
      {/* PDF Controls Toolbar */}
      <div className="border-b border-slate-200 bg-white px-2.5 py-1.5 shadow-2xs">
        <div className="flex items-center justify-between gap-2">
          <div className="flex items-center gap-1">
            <button
              type="button"
              title="이전 페이지"
              onClick={() => scrollToPage(currentPage - 1)}
              disabled={currentPage <= 1}
              className="flex h-8 w-8 items-center justify-center rounded-lg text-slate-700 hover:bg-slate-100 disabled:opacity-35"
            >
              <ChevronLeft className="h-4 w-4" />
            </button>
            <span className="min-w-[54px] text-center text-xs font-semibold text-slate-700">
              {currentPage} / {numPages || '-'}
            </span>
            <button
              type="button"
              title="다음 페이지"
              onClick={() => scrollToPage(currentPage + 1)}
              disabled={currentPage >= numPages}
              className="flex h-8 w-8 items-center justify-center rounded-lg text-slate-700 hover:bg-slate-100 disabled:opacity-35"
            >
              <ChevronRight className="h-4 w-4" />
            </button>
          </div>

          <div className="flex items-center gap-1">
            <button
              type="button"
              title="축소"
              onClick={() => setZoom((z) => Math.max(0.6, Math.round((z - 0.2) * 10) / 10))}
              className="flex h-8 w-8 items-center justify-center rounded-lg text-slate-700 hover:bg-slate-100"
            >
              <ZoomOut className="h-4 w-4" />
            </button>
            <button
              type="button"
              title="화면 맞춤"
              onClick={() => setZoom(1)}
              className="rounded-md bg-slate-100 px-2 py-1 text-xs font-semibold text-slate-700"
            >
              {Math.round(zoom * 100)}%
            </button>
            <button
              type="button"
              title="확대"
              onClick={() => setZoom((z) => Math.min(2.4, Math.round((z + 0.2) * 10) / 10))}
              className="flex h-8 w-8 items-center justify-center rounded-lg text-slate-700 hover:bg-slate-100"
            >
              <ZoomIn className="h-4 w-4" />
            </button>
            <button
              type="button"
              title="90도 회전"
              onClick={() => setRotation((r) => (r + 90) % 360)}
              className="flex h-8 w-8 items-center justify-center rounded-lg text-slate-700 hover:bg-slate-100"
            >
              <RotateCw className="h-4 w-4" />
            </button>
            <button
              type="button"
              title="텍스트 검색"
              onClick={() => setShowSearch((s) => !s)}
              className={`flex h-8 w-8 items-center justify-center rounded-lg ${
                showSearch ? 'bg-rose-600 text-white' : 'text-slate-700 hover:bg-slate-100'
              }`}
            >
              <Search className="h-4 w-4" />
            </button>
          </div>
        </div>

        {/* Search Bar */}
        {showSearch && (
          <div className="mt-2 flex items-center gap-1.5 border-t border-slate-100 pt-2">
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') handleSearch();
              }}
              placeholder="PDF 내 텍스트 검색..."
              className="h-8 flex-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 text-xs outline-none focus:border-rose-500 focus:bg-white"
            />
            <button
              type="button"
              onClick={handleSearch}
              disabled={searching}
              className="h-8 rounded-lg bg-rose-600 px-3 text-xs font-medium text-white hover:bg-rose-700"
            >
              {searching ? '검색 중' : '찾기'}
            </button>
            <button
              type="button"
              onClick={() => {
                setShowSearch(false);
                setSearchQuery('');
                setMatchedPages([]);
              }}
              className="flex h-8 w-8 items-center justify-center rounded-lg text-slate-500 hover:bg-slate-100"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
        )}

        {showSearch && matchedPages.length > 0 && (
          <div className="mt-1.5 flex flex-wrap items-center gap-1 text-[11px] text-slate-600">
            <span>검색 결과 ({matchedPages.length}페이지):</span>
            {matchedPages.map((p) => (
              <button
                key={p}
                type="button"
                onClick={() => scrollToPage(p)}
                className="rounded bg-rose-100 px-2 py-0.5 font-semibold text-rose-700 hover:bg-rose-200"
              >
                p.{p}
              </button>
            ))}
          </div>
        )}
      </div>

      {/* Scrollable PDF Pages */}
      <div ref={scrollContainerRef} className="flex-1 overflow-auto px-3 py-4">
        {loading ? (
          <div className="py-20 text-center text-sm text-slate-600">PDF 불러오는 중...</div>
        ) : (
          pdfDoc && (
            <div className="flex flex-col items-center gap-4 pb-8">
              {Array.from({ length: numPages }, (_, i) => i + 1).map((pageNum) => (
                <PdfPageCanvas
                  key={pageNum}
                  pdfDoc={pdfDoc}
                  pageNumber={pageNum}
                  zoom={zoom}
                  rotation={rotation}
                  containerWidth={containerWidth}
                  highlighted={matchedPages.includes(pageNum)}
                />
              ))}
            </div>
          )
        )}
      </div>
    </div>
  );
}
