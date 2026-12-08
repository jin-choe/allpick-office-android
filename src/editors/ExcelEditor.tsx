import { forwardRef, useEffect, useImperativeHandle, useMemo, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  Bold,
  ChevronDown,
  ChevronUp,
  Eraser,
  Italic,
  Maximize2,
  Minus,
  PaintBucket,
  Plus,
  Replace,
  Search,
  Trash2,
  X,
} from 'lucide-react';
import {
  cellKey,
  colIndexToLetter,
  evaluateSheetFormulas,
  ExcelSession,
  type CellModel,
  type SheetSnapshot,
} from '../engines/excelEngine';
import { usePinchZoom } from '../hooks/usePinchZoom';
import type { EditorHandle } from '../types/document';

interface ExcelEditorProps {
  data: Uint8Array;
  onDirtyChange: (dirty: boolean) => void;
}

interface SearchMatch {
  sheetIdx: number;
  r: number;
  c: number;
}

const FILL_COLORS = ['', '#fef9c3', '#dbeafe', '#dcfce7', '#fee2e2', '#e2e8f0'];
const MIN_ZOOM = 0.25;
const MAX_ZOOM = 2.5;
const DEFAULT_COL_W = 88;
const BASE_ROW_NUM_W = 38;

export const ExcelEditor = forwardRef<EditorHandle, ExcelEditorProps>(function ExcelEditor(
  { data, onDirtyChange },
  ref,
) {
  const sessionRef = useRef<ExcelSession | null>(null);
  const gridScrollRef = useRef<HTMLDivElement>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);

  const [sheets, setSheets] = useState<SheetSnapshot[]>([]);
  const [activeSheetIdx, setActiveSheetIdx] = useState(0);
  const [selected, setSelected] = useState<{ r: number; c: number }>({ r: 1, c: 1 });
  const [editingInline, setEditingInline] = useState(false);
  const [formulaText, setFormulaText] = useState('');
  const [showBgPicker, setShowBgPicker] = useState(false);
  const [zoom, setZoom] = useState(1);

  // Search & Replace state
  const [showSearch, setShowSearch] = useState(false);
  const [showReplace, setShowReplace] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [searchAllSheets, setSearchAllSheets] = useState(true);
  const [activeMatchIdx, setActiveMatchIdx] = useState(0);

  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);

  usePinchZoom(gridScrollRef, {
    min: MIN_ZOOM,
    max: MAX_ZOOM,
    zoom,
    setZoom,
    step: 0.02,
  });

  useEffect(() => {
    let cancelled = false;
    async function loadWorkbook() {
      setLoading(true);
      setError(null);
      try {
        const { session, sheets: loadedSheets } = await ExcelSession.load(data);
        if (!cancelled) {
          sessionRef.current = session;
          setSheets(loadedSheets);
          setActiveSheetIdx(0);
          setSelected({ r: 1, c: 1 });
          const firstCell = loadedSheets[0]?.cells[cellKey(1, 1)];
          setFormulaText(firstCell?.raw ?? '');
          setSearchQuery('');
          setShowSearch(false);
          setZoom(1);
          onDirtyChange(false);
        }
      } catch (err) {
        if (!cancelled) {
          setError(err instanceof Error ? err.message : 'Excel 파일을 읽지 못했습니다.');
        }
      } finally {
        if (!cancelled) setLoading(false);
      }
    }
    loadWorkbook();
    return () => {
      cancelled = true;
    };
  }, [data]);

  const activeSheet = sheets[activeSheetIdx];
  const selectedKey = cellKey(selected.r, selected.c);
  const selectedCell: CellModel = activeSheet?.cells[selectedKey] ?? { raw: '', display: '' };

  // Compute live search matches
  const searchMatches = useMemo<SearchMatch[]>(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q || sheets.length === 0) return [];
    const results: SearchMatch[] = [];
    const sheetIndices = searchAllSheets
      ? sheets.map((_, idx) => idx)
      : [activeSheetIdx];

    for (const sIdx of sheetIndices) {
      const sheet = sheets[sIdx];
      if (!sheet) continue;
      const entries = Object.entries(sheet.cells)
        .map(([k, cell]) => {
          const [rStr, cStr] = k.split(',');
          return { r: Number(rStr), c: Number(cStr), cell };
        })
        .sort((a, b) => (a.r !== b.r ? a.r - b.r : a.c - b.c));

      for (const { r, c, cell } of entries) {
        const disp = (cell.display ?? '').toLowerCase();
        const raw = (cell.raw ?? '').toLowerCase();
        if (disp.includes(q) || raw.includes(q)) {
          results.push({ sheetIdx: sIdx, r, c });
        }
      }
    }
    return results;
  }, [searchQuery, searchAllSheets, sheets, activeSheetIdx]);

  const activeSheetMatchSet = useMemo(() => {
    const set = new Set<string>();
    for (const m of searchMatches) {
      if (m.sheetIdx === activeSheetIdx) {
        set.add(cellKey(m.r, m.c));
      }
    }
    return set;
  }, [searchMatches, activeSheetIdx]);

  const scrollCellIntoView = (r: number, c: number) => {
    requestAnimationFrame(() => {
      const el = gridScrollRef.current?.querySelector(`[data-cell="${r},${c}"]`);
      if (el instanceof HTMLElement) {
        el.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'center' });
      }
    });
  };

  const jumpToMatch = (idx: number) => {
    if (searchMatches.length === 0) return;
    const normalized = ((idx % searchMatches.length) + searchMatches.length) % searchMatches.length;
    setActiveMatchIdx(normalized);
    const match = searchMatches[normalized];
    if (match.sheetIdx !== activeSheetIdx) {
      setActiveSheetIdx(match.sheetIdx);
    }
    setSelected({ r: match.r, c: match.c });
    setEditingInline(false);
    const cell = sheets[match.sheetIdx]?.cells[cellKey(match.r, match.c)];
    setFormulaText(cell?.raw ?? '');
    // Give React a frame when switching sheets before scrolling
    setTimeout(() => scrollCellIntoView(match.r, match.c), match.sheetIdx !== activeSheetIdx ? 40 : 0);
  };

  // Auto-jump to first match when search query changes
  useEffect(() => {
    if (searchQuery.trim() && searchMatches.length > 0) {
      setActiveMatchIdx(0);
      const first = searchMatches[0];
      if (first.sheetIdx !== activeSheetIdx) {
        setActiveSheetIdx(first.sheetIdx);
      }
      setSelected({ r: first.r, c: first.c });
      const cell = sheets[first.sheetIdx]?.cells[cellKey(first.r, first.c)];
      setFormulaText(cell?.raw ?? '');
      setTimeout(() => scrollCellIntoView(first.r, first.c), 30);
    } else {
      setActiveMatchIdx(0);
    }
  }, [searchQuery, searchAllSheets]);

  useImperativeHandle(
    ref,
    () => ({
      exportBytes: async () => {
        if (!sessionRef.current) throw new Error('Excel 워크북이 로드되지 않았습니다.');
        return sessionRef.current.syncAndExport(sheets);
      },
    }),
    [sheets],
  );

  const selectCell = (r: number, c: number, startEdit = false) => {
    setSelected({ r, c });
    setEditingInline(startEdit);
    const cell = activeSheet?.cells[cellKey(r, c)];
    setFormulaText(cell?.raw ?? '');
  };

  const commitCellValue = (r: number, c: number, raw: string) => {
    setSheets((prev) => {
      const next = [...prev];
      const sheet = next[activeSheetIdx];
      if (!sheet) return prev;
      const k = cellKey(r, c);
      const existing = sheet.cells[k] ?? { raw: '', display: '' };
      const updatedCells = {
        ...sheet.cells,
        [k]: { ...existing, raw, display: raw },
      };
      next[activeSheetIdx] = {
        ...sheet,
        cells: evaluateSheetFormulas(updatedCells),
      };
      return next;
    });
    onDirtyChange(true);
  };

  const updateSelectedStyle = (patch: Partial<CellModel>) => {
    setSheets((prev) => {
      const next = [...prev];
      const sheet = next[activeSheetIdx];
      if (!sheet) return prev;
      const k = cellKey(selected.r, selected.c);
      const existing = sheet.cells[k] ?? { raw: '', display: '' };
      next[activeSheetIdx] = {
        ...sheet,
        cells: {
          ...sheet.cells,
          [k]: { ...existing, ...patch },
        },
      };
      return next;
    });
    onDirtyChange(true);
  };

  const replaceCurrentMatch = () => {
    const q = searchQuery.trim();
    if (!q || searchMatches.length === 0) return;
    const match = searchMatches[activeMatchIdx];
    if (!match) return;
    const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(escaped, 'gi');
    setSheets((prev) =>
      prev.map((s, idx) => {
        if (idx !== match.sheetIdx) return s;
        const k = cellKey(match.r, match.c);
        const existing = s.cells[k];
        if (!existing) return s;
        const nextRaw = existing.raw.replace(regex, replaceText);
        const updatedCells = { ...s.cells, [k]: { ...existing, raw: nextRaw, display: nextRaw } };
        return { ...s, cells: evaluateSheetFormulas(updatedCells) };
      }),
    );
    if (match.sheetIdx === activeSheetIdx && selected.r === match.r && selected.c === match.c) {
      const existing = sheets[match.sheetIdx]?.cells[cellKey(match.r, match.c)];
      if (existing) setFormulaText(existing.raw.replace(regex, replaceText));
    }
    onDirtyChange(true);
  };

  const replaceAllMatches = () => {
    const q = searchQuery.trim();
    if (!q || searchMatches.length === 0) return;
    const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const regex = new RegExp(escaped, 'gi');
    const bySheet = new Map<number, SearchMatch[]>();
    for (const m of searchMatches) {
      const list = bySheet.get(m.sheetIdx) ?? [];
      list.push(m);
      bySheet.set(m.sheetIdx, list);
    }
    setSheets((prev) =>
      prev.map((s, idx) => {
        const list = bySheet.get(idx);
        if (!list || list.length === 0) return s;
        const updatedCells = { ...s.cells };
        for (const m of list) {
          const k = cellKey(m.r, m.c);
          const existing = updatedCells[k];
          if (!existing) continue;
          const nextRaw = existing.raw.replace(regex, replaceText);
          updatedCells[k] = { ...existing, raw: nextRaw, display: nextRaw };
        }
        return { ...s, cells: evaluateSheetFormulas(updatedCells) };
      }),
    );
    onDirtyChange(true);
  };

  const handleAddRow = () => {
    setSheets((prev) =>
      prev.map((s, idx) => (idx === activeSheetIdx ? { ...s, rowCount: s.rowCount + 10 } : s)),
    );
    onDirtyChange(true);
  };

  const handleAddCol = () => {
    setSheets((prev) =>
      prev.map((s, idx) => (idx === activeSheetIdx ? { ...s, colCount: s.colCount + 5 } : s)),
    );
    onDirtyChange(true);
  };

  const handleAddSheet = () => {
    const newName = `Sheet${sheets.length + 1}`;
    const newSheet: SheetSnapshot = {
      id: `new-${Date.now()}`,
      name: newName,
      rowCount: 25,
      colCount: 10,
      cells: {},
    };
    setSheets((prev) => [...prev, newSheet]);
    setActiveSheetIdx(sheets.length);
    setSelected({ r: 1, c: 1 });
    setFormulaText('');
    onDirtyChange(true);
  };

  const handleDeleteActiveSheet = () => {
    if (sheets.length <= 1) return;
    setSheets((prev) => prev.filter((_, idx) => idx !== activeSheetIdx));
    setActiveSheetIdx(Math.max(0, activeSheetIdx - 1));
    setSelected({ r: 1, c: 1 });
    onDirtyChange(true);
  };

  const handleFitWidth = () => {
    const el = gridScrollRef.current;
    if (!el || !activeSheet) return;
    const availW = el.clientWidth;
    if (availW <= 0) return;
    let baseTotal = BASE_ROW_NUM_W;
    for (let c = 1; c <= activeSheet.colCount; c++) {
      baseTotal += activeSheet.colWidths?.[c] ?? DEFAULT_COL_W;
    }
    const fit = Math.max(MIN_ZOOM, Math.min(1, Math.floor((availW / baseTotal) * 100) / 100));
    setZoom(fit);
    el.scrollLeft = 0;
  };

  if (loading) {
    return <div className="py-20 text-center text-sm text-slate-500">Excel 시트 불러오는 중...</div>;
  }

  if (error || !activeSheet) {
    return (
      <div className="p-6 text-center text-rose-600">
        <p className="font-semibold">Excel 파일을 열 수 없습니다</p>
        <p className="mt-1 text-sm text-slate-500">{error}</p>
      </div>
    );
  }

  const cellAddress = `${colIndexToLetter(selected.c)}${selected.r}`;
  const rowNumW = Math.max(20, Math.round(BASE_ROW_NUM_W * zoom));
  const rowH = Math.max(15, Math.round(30 * zoom));
  const headerH = Math.max(15, Math.round(26 * zoom));
  const fontPx = Math.max(6, Math.round(12 * zoom * 10) / 10);
  const cellPadX = Math.max(2, Math.round(6 * zoom));

  // Exact per-column widths (eliminates right-side whitespace at max horizontal scroll)
  const colPixelWidths: number[] = [];
  let totalTableWidth = rowNumW;
  for (let c = 1; c <= activeSheet.colCount; c++) {
    const baseW = activeSheet.colWidths?.[c] ?? DEFAULT_COL_W;
    const scaled = Math.max(22, Math.round(baseW * zoom));
    colPixelWidths.push(scaled);
    totalTableWidth += scaled;
  }

  const currentMatch = searchMatches[activeMatchIdx];

  return (
    <div className="flex h-full flex-col bg-slate-100">
      {/* Style + Pinned Search + Zoom Toolbar */}
      <div className="border-b border-slate-200 bg-white px-2 py-1.5">
        <div className="flex items-center gap-1.5">
          {/* Pinned Search Button (always visible, never scrolls away) */}
          <button
            type="button"
            title="단어·셀 검색"
            onClick={() => {
              setShowSearch((prev) => {
                const next = !prev;
                if (next) setTimeout(() => searchInputRef.current?.focus(), 40);
                return next;
              });
            }}
            className={`flex h-8 shrink-0 items-center gap-1 rounded-lg px-2.5 text-xs font-bold shadow-2xs transition ${
              showSearch
                ? 'bg-emerald-600 text-white'
                : 'bg-emerald-50 text-emerald-700 ring-1 ring-emerald-200 hover:bg-emerald-100'
            }`}
          >
            <Search className="h-3.5 w-3.5" /> 검색
          </button>

          <div className="h-5 w-px shrink-0 bg-slate-200" />

          <div className="no-scrollbar flex flex-1 items-center gap-1 overflow-x-auto">
            {/* Zoom Controls (25% ~ 250% + Fit Width) using clear - / + icons */}
            <button
              type="button"
              title="축소 (최소 25%)"
              onClick={() =>
                setZoom((z) => Math.max(MIN_ZOOM, Math.round((z - (z <= 0.5 ? 0.05 : 0.15)) * 100) / 100))
              }
              className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-slate-100 text-slate-700 hover:bg-slate-200"
            >
              <Minus className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              title="기본 배율(100%)"
              onClick={() => setZoom(1)}
              className="h-8 shrink-0 rounded-lg bg-slate-100 px-2 text-[11px] font-bold text-slate-700 hover:bg-slate-200"
            >
              {Math.round(zoom * 100)}%
            </button>
            <button
              type="button"
              title="확대 (최대 250%)"
              onClick={() =>
                setZoom((z) => Math.min(MAX_ZOOM, Math.round((z + (z < 0.5 ? 0.05 : 0.15)) * 100) / 100))
              }
              className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-slate-100 text-slate-700 hover:bg-slate-200"
            >
              <Plus className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              title="화면 폭 맞춤"
              onClick={handleFitWidth}
              className="flex h-8 shrink-0 items-center gap-1 rounded-lg bg-slate-100 px-2 text-[11px] font-semibold text-slate-700 hover:bg-slate-200"
            >
              <Maximize2 className="h-3 w-3" /> 맞춤
            </button>

            <div className="mx-1 h-5 w-px shrink-0 bg-slate-200" />

          <button
            type="button"
            title="굵게"
            onClick={() => updateSelectedStyle({ bold: !selectedCell.bold })}
            className={`flex h-8 w-8 shrink-0 items-center justify-center rounded-lg ${
              selectedCell.bold ? 'bg-emerald-600 text-white' : 'text-slate-700 hover:bg-slate-100'
            }`}
          >
            <Bold className="h-4 w-4" />
          </button>
          <button
            type="button"
            title="기울임"
            onClick={() => updateSelectedStyle({ italic: !selectedCell.italic })}
            className={`flex h-8 w-8 shrink-0 items-center justify-center rounded-lg ${
              selectedCell.italic ? 'bg-emerald-600 text-white' : 'text-slate-700 hover:bg-slate-100'
            }`}
          >
            <Italic className="h-4 w-4" />
          </button>
          <button
            type="button"
            title="배경색"
            onClick={() => setShowBgPicker((v) => !v)}
            className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-slate-700 hover:bg-slate-100"
          >
            <PaintBucket className="h-4 w-4" />
          </button>

          <div className="mx-1 h-5 w-px shrink-0 bg-slate-200" />

          <button
            type="button"
            title="왼쪽 정렬"
            onClick={() => updateSelectedStyle({ align: 'left' })}
            className={`flex h-8 w-8 shrink-0 items-center justify-center rounded-lg ${
              selectedCell.align === 'left' ? 'bg-emerald-100 text-emerald-700' : 'text-slate-700'
            }`}
          >
            <AlignLeft className="h-4 w-4" />
          </button>
          <button
            type="button"
            title="가운데 정렬"
            onClick={() => updateSelectedStyle({ align: 'center' })}
            className={`flex h-8 w-8 shrink-0 items-center justify-center rounded-lg ${
              selectedCell.align === 'center' ? 'bg-emerald-100 text-emerald-700' : 'text-slate-700'
            }`}
          >
            <AlignCenter className="h-4 w-4" />
          </button>
          <button
            type="button"
            title="오른쪽 정렬"
            onClick={() => updateSelectedStyle({ align: 'right' })}
            className={`flex h-8 w-8 shrink-0 items-center justify-center rounded-lg ${
              selectedCell.align === 'right' ? 'bg-emerald-100 text-emerald-700' : 'text-slate-700'
            }`}
          >
            <AlignRight className="h-4 w-4" />
          </button>

          <div className="mx-1 h-5 w-px shrink-0 bg-slate-200" />

          <button
            type="button"
            title="셀 지우기"
            onClick={() => {
              setFormulaText('');
              commitCellValue(selected.r, selected.c, '');
            }}
            className="flex h-8 shrink-0 items-center gap-1 rounded-lg px-2 text-xs text-slate-700 hover:bg-slate-100"
          >
            <Eraser className="h-3.5 w-3.5" /> 지우기
          </button>
          <button
            type="button"
            onClick={handleAddRow}
            className="flex h-8 shrink-0 items-center gap-1 rounded-lg bg-slate-100 px-2 text-xs font-medium text-slate-700 hover:bg-slate-200"
          >
            <Plus className="h-3.5 w-3.5" /> 행 +10
          </button>
            <button
              type="button"
              onClick={handleAddCol}
              className="flex h-8 shrink-0 items-center gap-1 rounded-lg bg-slate-100 px-2 text-xs font-medium text-slate-700 hover:bg-slate-200"
            >
              <Plus className="h-3.5 w-3.5" /> 열 +5
            </button>
          </div>
        </div>

        {/* Excel Search & Replace Bar */}
        {showSearch && (
          <div className="mt-1.5 space-y-1.5 border-t border-slate-100 pt-1.5">
            <div className="flex flex-wrap items-center gap-1.5">
              <div className="relative flex min-w-[140px] flex-1 items-center">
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
                    }
                  }}
                  placeholder="셀 내용 또는 수식 검색..."
                  className="h-8 w-full rounded-lg border border-slate-200 bg-slate-50 pr-2 pl-8 text-xs text-slate-900 outline-none focus:border-emerald-500 focus:bg-white"
                />
              </div>

              <button
                type="button"
                onClick={() => setSearchAllSheets((v) => !v)}
                className={`h-8 shrink-0 rounded-lg px-2 text-[11px] font-semibold ${
                  searchAllSheets
                    ? 'bg-emerald-50 text-emerald-700 ring-1 ring-emerald-200'
                    : 'bg-slate-100 text-slate-600'
                }`}
              >
                {searchAllSheets ? '전체 시트' : '현재 시트'}
              </button>

              <button
                type="button"
                onClick={() => setShowReplace((v) => !v)}
                title="찾아 바꾸기"
                className={`flex h-8 shrink-0 items-center gap-1 rounded-lg px-2 text-[11px] font-semibold ${
                  showReplace ? 'bg-slate-800 text-white' : 'bg-slate-100 text-slate-700'
                }`}
              >
                <Replace className="h-3 w-3" /> 바꾸기
              </button>

              <span className="shrink-0 text-[11px] font-semibold text-slate-600 tabular-nums">
                {searchQuery.trim()
                  ? searchMatches.length > 0
                    ? `${activeMatchIdx + 1} / ${searchMatches.length}`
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
                  placeholder="바꿀 내용 입력..."
                  className="h-8 flex-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 text-xs text-slate-900 outline-none focus:border-emerald-500 focus:bg-white"
                />
                <button
                  type="button"
                  disabled={searchMatches.length === 0}
                  onClick={replaceCurrentMatch}
                  className="h-8 shrink-0 rounded-lg bg-emerald-600 px-2.5 text-[11px] font-bold text-white disabled:opacity-40"
                >
                  바꾸기
                </button>
                <button
                  type="button"
                  disabled={searchMatches.length === 0}
                  onClick={replaceAllMatches}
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
            <span className="text-xs text-slate-500">셀 배경:</span>
            {FILL_COLORS.map((hex) => (
              <button
                key={hex || 'none'}
                type="button"
                onClick={() => {
                  updateSelectedStyle({ bg: hex || undefined });
                  setShowBgPicker(false);
                }}
                className="flex h-6 w-6 items-center justify-center rounded-full border border-slate-300 text-[10px]"
                style={{ backgroundColor: hex || '#ffffff' }}
              >
                {!hex && '✕'}
              </button>
            ))}
          </div>
        )}
      </div>

      {/* Formula Bar */}
      <div className="flex items-center gap-2 border-b border-slate-200 bg-slate-50 px-2.5 py-1.5">
        <span className="w-12 shrink-0 rounded bg-white px-2 py-1 text-center text-xs font-bold text-emerald-700 ring-1 ring-slate-200">
          {cellAddress}
        </span>
        <span className="text-xs font-serif italic text-slate-400">fx</span>
        <input
          type="text"
          value={formulaText}
          placeholder="값 또는 수식 (예: =SUM(B2:B4))"
          onChange={(e) => {
            setFormulaText(e.target.value);
            commitCellValue(selected.r, selected.c, e.target.value);
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              selectCell(Math.min(activeSheet.rowCount, selected.r + 1), selected.c, false);
            }
          }}
          className="h-8 flex-1 rounded-md border border-slate-200 bg-white px-2.5 text-sm text-slate-900 outline-none focus:border-emerald-500"
        />
      </div>

      {/* 2D Scrollable Grid with exact fixed colgroup widths (zero right whitespace) */}
      <div
        ref={gridScrollRef}
        className="flex-1 overflow-auto overscroll-x-none bg-slate-100"
      >
        <table
          className="table-fixed border-collapse bg-white"
          style={{
            width: `${totalTableWidth}px`,
            minWidth: `${totalTableWidth}px`,
            maxWidth: `${totalTableWidth}px`,
            fontSize: `${fontPx}px`,
            WebkitTextSizeAdjust: 'none',
            textSizeAdjust: 'none',
          }}
        >
          <colgroup>
            <col style={{ width: `${rowNumW}px` }} />
            {colPixelWidths.map((w, idx) => (
              <col key={idx} style={{ width: `${w}px` }} />
            ))}
          </colgroup>
          <thead>
            <tr>
              <th
                style={{ height: headerH, width: rowNumW }}
                className="sticky top-0 left-0 z-20 border border-slate-300 bg-slate-100 text-slate-400"
              />
              {Array.from({ length: activeSheet.colCount }, (_, i) => i + 1).map((c) => (
                <th
                  key={c}
                  style={{ height: headerH, paddingLeft: cellPadX, paddingRight: cellPadX }}
                  className={`sticky top-0 z-10 overflow-hidden text-ellipsis whitespace-nowrap border border-slate-300 font-semibold ${
                    selected.c === c
                      ? 'bg-emerald-100 text-emerald-800'
                      : 'bg-slate-100 text-slate-600'
                  }`}
                >
                  {colIndexToLetter(c)}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {Array.from({ length: activeSheet.rowCount }, (_, i) => i + 1).map((r) => (
              <tr key={r}>
                <td
                  style={{ height: rowH, width: rowNumW }}
                  className={`sticky left-0 z-10 border border-slate-300 text-center font-medium ${
                    selected.r === r
                      ? 'bg-emerald-100 text-emerald-800'
                      : 'bg-slate-100 text-slate-500'
                  }`}
                >
                  {r}
                </td>
                {Array.from({ length: activeSheet.colCount }, (_, i) => i + 1).map((c) => {
                  const k = cellKey(r, c);
                  const isSel = selected.r === r && selected.c === c;
                  const isMatch = activeSheetMatchSet.has(k);
                  const isActiveMatch =
                    currentMatch &&
                    currentMatch.sheetIdx === activeSheetIdx &&
                    currentMatch.r === r &&
                    currentMatch.c === c;
                  const cell = activeSheet.cells[k];
                  const textAlign =
                    cell?.align ??
                    (cell?.display && !Number.isNaN(Number(cell.display.replace(/,/g, '')))
                      ? 'right'
                      : 'left');
                  const cellFontPx = cell?.fontSize
                    ? Math.max(5.5, Math.round(cell.fontSize * (96 / 72) * zoom * 10) / 10)
                    : fontPx;
                  const bgColor = isActiveMatch
                    ? '#fde047'
                    : isMatch
                      ? '#fef9c3'
                      : cell?.bg || undefined;

                  return (
                    <td
                      key={c}
                      data-cell={k}
                      onClick={() => selectCell(r, c, false)}
                      onDoubleClick={() => selectCell(r, c, true)}
                      style={{
                        height: rowH,
                        paddingLeft: cellPadX,
                        paddingRight: cellPadX,
                        backgroundColor: bgColor,
                        color: cell?.color || '#0f172a',
                        fontSize: `${cellFontPx}px`,
                        fontWeight: cell?.bold ? 700 : 400,
                        fontStyle: cell?.italic ? 'italic' : 'normal',
                        textAlign,
                      }}
                      className={`overflow-hidden text-ellipsis whitespace-nowrap border border-slate-200 ${
                        isSel
                          ? 'relative z-[5] ring-2 ring-inset ring-emerald-600'
                          : isActiveMatch
                            ? 'relative z-[4] ring-2 ring-inset ring-amber-500'
                            : ''
                      }`}
                    >
                      {isSel && editingInline ? (
                        <input
                          autoFocus
                          value={formulaText}
                          onChange={(e) => {
                            setFormulaText(e.target.value);
                            commitCellValue(r, c, e.target.value);
                          }}
                          onBlur={() => setEditingInline(false)}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') {
                              setEditingInline(false);
                              selectCell(Math.min(activeSheet.rowCount, r + 1), c, false);
                            }
                          }}
                          style={{ fontSize: `${cellFontPx}px` }}
                          className="h-full w-full bg-white text-slate-900 outline-none"
                        />
                      ) : (
                        cell?.display ?? ''
                      )}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Bottom Sheet Tabs */}
      <div className="safe-bottom flex items-center gap-1.5 border-t border-slate-200 bg-slate-50 px-2 py-1.5">
        <div className="no-scrollbar flex flex-1 items-center gap-1 overflow-x-auto">
          {sheets.map((s, idx) => (
            <button
              key={s.id}
              type="button"
              onClick={() => {
                setActiveSheetIdx(idx);
                setSelected({ r: 1, c: 1 });
                setFormulaText(s.cells[cellKey(1, 1)]?.raw ?? '');
              }}
              className={`shrink-0 rounded-md px-3 py-1.5 text-xs font-medium transition ${
                idx === activeSheetIdx
                  ? 'bg-emerald-600 text-white shadow-2xs'
                  : 'bg-white text-slate-700 ring-1 ring-slate-200'
              }`}
            >
              {s.name}
            </button>
          ))}
        </div>
        <button
          type="button"
          title="시트 추가"
          onClick={handleAddSheet}
          className="flex h-8 w-8 shrink-0 items-center justify-center rounded-md bg-white text-emerald-700 ring-1 ring-slate-200 hover:bg-emerald-50"
        >
          <Plus className="h-4 w-4" />
        </button>
        {sheets.length > 1 && (
          <button
            type="button"
            title="현재 시트 삭제"
            onClick={handleDeleteActiveSheet}
            className="flex h-8 w-8 shrink-0 items-center justify-center rounded-md bg-white text-rose-600 ring-1 ring-slate-200 hover:bg-rose-50"
          >
            <Trash2 className="h-4 w-4" />
          </button>
        )}
      </div>
    </div>
  );
});
