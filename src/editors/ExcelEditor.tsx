import { forwardRef, useEffect, useImperativeHandle, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  Bold,
  Eraser,
  Italic,
  PaintBucket,
  Plus,
  Trash2,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import {
  cellKey,
  colIndexToLetter,
  evaluateSheetFormulas,
  ExcelSession,
  type CellModel,
  type SheetSnapshot,
} from '../engines/excelEngine';
import type { EditorHandle } from '../types/document';

interface ExcelEditorProps {
  data: Uint8Array;
  onDirtyChange: (dirty: boolean) => void;
}

const FILL_COLORS = ['', '#fef9c3', '#dbeafe', '#dcfce7', '#fee2e2', '#e2e8f0'];

export const ExcelEditor = forwardRef<EditorHandle, ExcelEditorProps>(function ExcelEditor(
  { data, onDirtyChange },
  ref,
) {
  const sessionRef = useRef<ExcelSession | null>(null);
  const pinchStartRef = useRef<{ dist: number; zoom: number } | null>(null);

  const [sheets, setSheets] = useState<SheetSnapshot[]>([]);
  const [activeSheetIdx, setActiveSheetIdx] = useState(0);
  const [selected, setSelected] = useState<{ r: number; c: number }>({ r: 1, c: 1 });
  const [editingInline, setEditingInline] = useState(false);
  const [formulaText, setFormulaText] = useState('');
  const [showBgPicker, setShowBgPicker] = useState(false);
  const [zoom, setZoom] = useState(1);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);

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
      rowCount: 30,
      colCount: 12,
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

  // Pinch-to-zoom support on touch devices
  const getTouchDistance = (touches: React.TouchList): number => {
    const dx = touches[0].clientX - touches[1].clientX;
    const dy = touches[0].clientY - touches[1].clientY;
    return Math.hypot(dx, dy);
  };

  const handleTouchStart = (e: React.TouchEvent) => {
    if (e.touches.length === 2) {
      pinchStartRef.current = {
        dist: getTouchDistance(e.touches),
        zoom,
      };
    }
  };

  const handleTouchMove = (e: React.TouchEvent) => {
    if (e.touches.length === 2 && pinchStartRef.current) {
      const dist = getTouchDistance(e.touches);
      if (pinchStartRef.current.dist > 10) {
        const scale = dist / pinchStartRef.current.dist;
        const nextZoom = Math.max(0.6, Math.min(2.2, Math.round(pinchStartRef.current.zoom * scale * 20) / 20));
        setZoom(nextZoom);
      }
    }
  };

  const handleTouchEnd = (e: React.TouchEvent) => {
    if (e.touches.length < 2) {
      pinchStartRef.current = null;
    }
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
  const colMinW = Math.round(92 * zoom);
  const colMaxW = Math.round(180 * zoom);
  const rowH = Math.round(32 * zoom);
  const headerH = Math.round(28 * zoom);
  const rowNumW = Math.round(40 * zoom);
  const fontPx = Math.max(9, Math.round(12 * zoom));

  return (
    <div className="flex h-full flex-col bg-slate-100">
      {/* Style + Zoom Toolbar */}
      <div className="border-b border-slate-200 bg-white px-2 py-1.5">
        <div className="no-scrollbar flex items-center gap-1 overflow-x-auto">
          {/* Zoom Controls */}
          <button
            type="button"
            title="축소"
            onClick={() => setZoom((z) => Math.max(0.6, Math.round((z - 0.15) * 100) / 100))}
            className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-slate-700 hover:bg-slate-100"
          >
            <ZoomOut className="h-4 w-4" />
          </button>
          <button
            type="button"
            title="기본 배율(100%)"
            onClick={() => setZoom(1)}
            className="h-7 shrink-0 rounded-md bg-slate-100 px-2 text-[11px] font-bold text-slate-700 hover:bg-slate-200"
          >
            {Math.round(zoom * 100)}%
          </button>
          <button
            type="button"
            title="확대"
            onClick={() => setZoom((z) => Math.min(2.2, Math.round((z + 0.15) * 100) / 100))}
            className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg text-slate-700 hover:bg-slate-100"
          >
            <ZoomIn className="h-4 w-4" />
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

      {/* 2D Scrollable Grid with Pinch-to-Zoom */}
      <div
        className="flex-1 overflow-auto bg-white"
        onTouchStart={handleTouchStart}
        onTouchMove={handleTouchMove}
        onTouchEnd={handleTouchEnd}
      >
        <table className="border-collapse" style={{ fontSize: `${fontPx}px` }}>
          <thead>
            <tr>
              <th
                style={{ height: headerH, width: rowNumW, minWidth: rowNumW }}
                className="sticky top-0 left-0 z-20 border border-slate-300 bg-slate-100 text-slate-400"
              />
              {Array.from({ length: activeSheet.colCount }, (_, i) => i + 1).map((c) => (
                <th
                  key={c}
                  style={{ height: headerH, minWidth: colMinW }}
                  className={`sticky top-0 z-10 border border-slate-300 px-2 font-semibold ${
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
                  style={{ height: rowH, width: rowNumW, minWidth: rowNumW }}
                  className={`sticky left-0 z-10 border border-slate-300 text-center font-medium ${
                    selected.r === r
                      ? 'bg-emerald-100 text-emerald-800'
                      : 'bg-slate-100 text-slate-500'
                  }`}
                >
                  {r}
                </td>
                {Array.from({ length: activeSheet.colCount }, (_, i) => i + 1).map((c) => {
                  const isSel = selected.r === r && selected.c === c;
                  const cell = activeSheet.cells[cellKey(r, c)];
                  const textAlign =
                    cell?.align ??
                    (cell?.display && !Number.isNaN(Number(cell.display)) ? 'right' : 'left');
                  return (
                    <td
                      key={c}
                      onClick={() => selectCell(r, c, false)}
                      onDoubleClick={() => selectCell(r, c, true)}
                      style={{
                        height: rowH,
                        maxWidth: colMaxW,
                        backgroundColor: cell?.bg || undefined,
                        color: cell?.color || '#0f172a',
                        fontWeight: cell?.bold ? 700 : 400,
                        fontStyle: cell?.italic ? 'italic' : 'normal',
                        textAlign,
                      }}
                      className={`truncate border border-slate-200 px-2 ${
                        isSel ? 'relative z-[5] ring-2 ring-inset ring-emerald-600' : ''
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
                          style={{ fontSize: `${fontPx}px` }}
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
