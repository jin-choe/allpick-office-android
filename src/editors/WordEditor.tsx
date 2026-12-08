import { forwardRef, useCallback, useEffect, useImperativeHandle, useRef, useState } from 'react';
import { EditorContent, Extension, useEditor } from '@tiptap/react';
import StarterKit from '@tiptap/starter-kit';
import Underline from '@tiptap/extension-underline';
import TextAlign from '@tiptap/extension-text-align';
import Table from '@tiptap/extension-table';
import TableRow from '@tiptap/extension-table-row';
import TableCell from '@tiptap/extension-table-cell';
import TableHeader from '@tiptap/extension-table-header';
import TextStyle from '@tiptap/extension-text-style';
import Color from '@tiptap/extension-color';
import Highlight from '@tiptap/extension-highlight';
import Image from '@tiptap/extension-image';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  Bold,
  ChevronDown,
  ChevronUp,
  Heading1,
  Heading2,
  Highlighter,
  ImagePlus,
  Italic,
  List,
  ListOrdered,
  Maximize2,
  Minus,
  Plus,
  Redo2,
  Replace,
  Search,
  Strikethrough,
  Table as TableIcon,
  Trash2,
  Underline as UnderlineIcon,
  Undo2,
  X,
} from 'lucide-react';
import { docxBytesToHtml, tiptapJsonToDocxBytes } from '../engines/docxEngine';
import { usePinchZoom } from '../hooks/usePinchZoom';
import type { EditorHandle } from '../types/document';

interface WordEditorProps {
  data: Uint8Array;
  onDirtyChange: (dirty: boolean) => void;
}

interface WordMatchRange {
  from: number;
  to: number;
}

interface SearchPluginState {
  query: string;
  activeIndex: number;
  matches: WordMatchRange[];
  decorations: DecorationSet;
}

const WORD_SEARCH_KEY = new PluginKey<SearchPluginState>('wordSearchHighlight');

function findDocMatches(doc: Parameters<typeof DecorationSet.create>[0], query: string): WordMatchRange[] {
  const q = query.trim().toLowerCase();
  if (!q) return [];
  const results: WordMatchRange[] = [];
  doc.descendants((node, pos) => {
    if (!node.isText || !node.text) return;
    const lower = node.text.toLowerCase();
    let idx = lower.indexOf(q);
    while (idx !== -1) {
      results.push({ from: pos + idx, to: pos + idx + q.length });
      idx = lower.indexOf(q, idx + Math.max(1, q.length));
    }
  });
  return results;
}

function buildSearchState(
  doc: Parameters<typeof DecorationSet.create>[0],
  query: string,
  activeIndex: number,
): SearchPluginState {
  const matches = findDocMatches(doc, query);
  const safeIdx = matches.length > 0 ? ((activeIndex % matches.length) + matches.length) % matches.length : 0;
  const decos = matches.map((m, i) =>
    Decoration.inline(m.from, m.to, {
      class: i === safeIdx ? 'word-search-match-active' : 'word-search-match',
    }),
  );
  return {
    query,
    activeIndex: safeIdx,
    matches,
    decorations: DecorationSet.create(doc, decos),
  };
}

const WordSearchExtension = Extension.create({
  name: 'wordSearchHighlight',
  addProseMirrorPlugins() {
    return [
      new Plugin<SearchPluginState>({
        key: WORD_SEARCH_KEY,
        state: {
          init: (_, { doc }) => buildSearchState(doc, '', 0),
          apply: (tr, prev, _oldState, newState) => {
            const meta = tr.getMeta(WORD_SEARCH_KEY) as { query?: string; activeIndex?: number } | undefined;
            if (meta) {
              const nextQuery = meta.query !== undefined ? meta.query : prev.query;
              const nextIdx = meta.activeIndex !== undefined ? meta.activeIndex : prev.activeIndex;
              return buildSearchState(newState.doc, nextQuery, nextIdx);
            }
            if (tr.docChanged && prev.query.trim()) {
              return buildSearchState(newState.doc, prev.query, prev.activeIndex);
            }
            return prev;
          },
        },
        props: {
          decorations(state) {
            return WORD_SEARCH_KEY.getState(state)?.decorations ?? DecorationSet.empty;
          },
        },
      }),
    ];
  },
});

const TEXT_COLORS = ['#0f172a', '#1d4ed8', '#dc2626', '#047857', '#d97706', '#64748b'];
const FONT_SIZE_OPTIONS = ['8pt', '9pt', '10pt', '11pt', '12pt', '14pt', '16pt', '18pt', '20pt', '24pt', '28pt', '36pt'];
const BASE_PAGE_WIDTH = 600; // Balanced logical A4 printable page width for crisp mobile readability + compact tables
const MIN_ZOOM = 0.35;
const MAX_ZOOM = 2.5;

/** Preserves and edits inline `font-size` (in pt/px) on TipTap textStyle marks */
const FontSizeExtension = Extension.create({
  name: 'fontSize',
  addGlobalAttributes() {
    return [
      {
        types: ['textStyle'],
        attributes: {
          fontSize: {
            default: null,
            parseHTML: (element) => element.style.fontSize || null,
            renderHTML: (attributes) => {
              if (!attributes.fontSize) return {};
              return { style: `font-size: ${attributes.fontSize}` };
            },
          },
        },
      },
    ];
  },
});

const StyledTableCell = TableCell.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      backgroundColor: {
        default: null,
        parseHTML: (el) => el.style.backgroundColor || null,
        renderHTML: (attrs) =>
          attrs.backgroundColor ? { style: `background-color: ${attrs.backgroundColor}` } : {},
      },
    };
  },
});

const StyledTableHeader = TableHeader.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      backgroundColor: {
        default: null,
        parseHTML: (el) => el.style.backgroundColor || null,
        renderHTML: (attrs) =>
          attrs.backgroundColor ? { style: `background-color: ${attrs.backgroundColor}` } : {},
      },
    };
  },
});

export const WordEditor = forwardRef<EditorHandle, WordEditorProps>(function WordEditor(
  { data, onDirtyChange },
  ref,
) {
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [showColorPicker, setShowColorPicker] = useState(false);
  const [fitScale, setFitScale] = useState(1);
  const [zoom, setZoom] = useState(1);

  // Search & Replace state
  const [showSearch, setShowSearch] = useState(false);
  const [showReplace, setShowReplace] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [matchCount, setMatchCount] = useState(0);
  const [activeMatchIdx, setActiveMatchIdx] = useState(0);

  const imageInputRef = useRef<HTMLInputElement>(null);
  const scrollWrapRef = useRef<HTMLDivElement>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);
  const isInitialLoad = useRef(true);

  usePinchZoom(scrollWrapRef, {
    min: MIN_ZOOM,
    max: MAX_ZOOM,
    zoom,
    setZoom,
    step: 0.02,
  });

  // Measure viewport to compute authentic A4 fit-to-width scale
  useEffect(() => {
    const el = scrollWrapRef.current;
    if (!el) return;
    const measure = () => {
      const avail = Math.max(240, el.clientWidth - 20);
      const fit = Math.min(1, Math.round((avail / BASE_PAGE_WIDTH) * 1000) / 1000);
      setFitScale(fit);
    };
    measure();
    const obs = new ResizeObserver(measure);
    obs.observe(el);
    return () => obs.disconnect();
  }, []);

  const editor = useEditor({
    extensions: [
      StarterKit,
      Underline,
      TextStyle,
      FontSizeExtension,
      Color,
      Highlight.configure({ multicolor: false }),
      TextAlign.configure({ types: ['heading', 'paragraph'] }),
      Table.configure({ resizable: false }),
      TableRow,
      StyledTableHeader,
      StyledTableCell,
      Image.configure({ allowBase64: true }),
      WordSearchExtension,
    ],
    content: '',
    onUpdate: ({ editor: ed }) => {
      if (!isInitialLoad.current) {
        onDirtyChange(true);
      }
      const st = WORD_SEARCH_KEY.getState(ed.state);
      if (st) {
        setMatchCount(st.matches.length);
        setActiveMatchIdx(st.activeIndex);
      }
    },
  });

  const syncSearchPlugin = useCallback(
    (q: string, idx: number, shouldScroll = true) => {
      if (!editor) return;
      const tr = editor.state.tr.setMeta(WORD_SEARCH_KEY, { query: q, activeIndex: idx });
      editor.view.dispatch(tr);
      const nextSt = WORD_SEARCH_KEY.getState(editor.state);
      setMatchCount(nextSt?.matches.length ?? 0);
      setActiveMatchIdx(nextSt?.activeIndex ?? 0);
      if (shouldScroll && nextSt && nextSt.matches.length > 0) {
        requestAnimationFrame(() => {
          const el = scrollWrapRef.current?.querySelector('.word-search-match-active');
          if (el instanceof HTMLElement) {
            el.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'center' });
          }
        });
      }
    },
    [editor],
  );

  useEffect(() => {
    if (!editor) return;
    syncSearchPlugin(searchQuery, 0, Boolean(searchQuery.trim()));
  }, [searchQuery, editor, syncSearchPlugin]);

  useEffect(() => {
    let cancelled = false;
    async function loadDoc() {
      if (!editor) return;
      setLoading(true);
      setError(null);
      isInitialLoad.current = true;
      try {
        const { html } = await docxBytesToHtml(data);
        if (!cancelled) {
          editor.commands.setContent(html, false);
          setZoom(1);
          setSearchQuery('');
          setShowSearch(false);
          setShowReplace(false);
          onDirtyChange(false);
          setTimeout(() => {
            isInitialLoad.current = false;
          }, 50);
        }
      } catch (err) {
        if (!cancelled) {
          setError(err instanceof Error ? err.message : 'Word 문서를 읽지 못했습니다.');
        }
      } finally {
        if (!cancelled) setLoading(false);
      }
    }
    loadDoc();
    return () => {
      cancelled = true;
    };
  }, [data, editor]);

  useImperativeHandle(
    ref,
    () => ({
      exportBytes: async () => {
        if (!editor) throw new Error('에디터가 준비되지 않았습니다.');
        return tiptapJsonToDocxBytes(editor.getJSON());
      },
    }),
    [editor],
  );

  const handleInsertImage = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !editor) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        editor.chain().focus().setImage({ src: reader.result }).run();
        onDirtyChange(true);
      }
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  const handleReplaceCurrent = () => {
    if (!editor || matchCount === 0) return;
    const st = WORD_SEARCH_KEY.getState(editor.state);
    if (!st || st.matches.length === 0) return;
    const target = st.matches[st.activeIndex];
    if (!target) return;
    const tr = editor.state.tr.insertText(replaceText, target.from, target.to);
    editor.view.dispatch(tr);
    onDirtyChange(true);
    setTimeout(() => syncSearchPlugin(searchQuery, st.activeIndex, true), 20);
  };

  const handleReplaceAll = () => {
    if (!editor || matchCount === 0) return;
    const st = WORD_SEARCH_KEY.getState(editor.state);
    if (!st || st.matches.length === 0) return;
    const tr = editor.state.tr;
    for (let i = st.matches.length - 1; i >= 0; i--) {
      const m = st.matches[i];
      tr.insertText(replaceText, m.from, m.to);
    }
    editor.view.dispatch(tr);
    onDirtyChange(true);
    setTimeout(() => syncSearchPlugin(searchQuery, 0, false), 20);
  };

  const currentFontSize = (editor?.getAttributes('textStyle')?.fontSize as string | undefined) || '11pt';

  const applyFontSize = (sizeStr: string) => {
    if (!editor) return;
    editor.chain().focus().setMark('textStyle', { fontSize: sizeStr }).run();
  };

  if (error) {
    return (
      <div className="p-6 text-center text-rose-600">
        <p className="font-semibold">문서를 열 수 없습니다</p>
        <p className="mt-1 text-sm text-slate-500">{error}</p>
      </div>
    );
  }

  const ToolBtn = ({
    active,
    onClick,
    title,
    children,
  }: {
    active?: boolean;
    onClick: () => void;
    title: string;
    children: React.ReactNode;
  }) => (
    <button
      type="button"
      title={title}
      onClick={onClick}
      className={`flex h-8 w-8 shrink-0 items-center justify-center rounded-lg transition ${
        active
          ? 'bg-blue-600 text-white shadow-xs'
          : 'text-slate-700 hover:bg-slate-100 active:bg-slate-200'
      }`}
    >
      {children}
    </button>
  );

  const inTable = editor?.isActive('table') ?? false;
  const effectiveZoom = Math.round(fitScale * zoom * 1000) / 1000;

  return (
    <div className="flex h-full flex-col bg-slate-100">
      {/* Pinned Search + Formatting + Zoom Toolbar */}
      <div className="border-b border-slate-200 bg-white px-2 py-1.5 shadow-2xs">
        <div className="flex items-center gap-1.5">
          {/* Pinned Search Button */}
          <button
            type="button"
            title="문서 내 단어 검색"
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
                ? 'bg-blue-600 text-white'
                : 'bg-blue-50 text-blue-700 ring-1 ring-blue-200 hover:bg-blue-100'
            }`}
          >
            <Search className="h-3.5 w-3.5" /> 검색
          </button>

          <div className="h-5 w-px shrink-0 bg-slate-200" />

          <div className="no-scrollbar flex flex-1 items-center gap-1 overflow-x-auto">
            {/* Zoom Controls (35% ~ 250% + Fit Page) using clear - / + icons */}
            <button
              type="button"
              title="축소"
              onClick={() => setZoom((z) => Math.max(MIN_ZOOM, Math.round((z - 0.15) * 100) / 100))}
              className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-slate-100 text-slate-700 hover:bg-slate-200"
            >
              <Minus className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              title="화면 맞춤 (100%)"
              onClick={() => setZoom(1)}
              className="h-8 shrink-0 rounded-lg bg-slate-100 px-2 text-[11px] font-bold text-slate-700 hover:bg-slate-200"
            >
              {Math.round(zoom * 100)}%
            </button>
            <button
              type="button"
              title="확대"
              onClick={() => setZoom((z) => Math.min(MAX_ZOOM, Math.round((z + 0.15) * 100) / 100))}
              className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-slate-100 text-slate-700 hover:bg-slate-200"
            >
              <Plus className="h-3.5 w-3.5" />
            </button>
            <button
              type="button"
              title="화면 폭 맞춤"
              onClick={() => setZoom(1)}
              className="flex h-8 shrink-0 items-center gap-1 rounded-lg bg-slate-100 px-2 text-[11px] font-semibold text-slate-700 hover:bg-slate-200"
            >
              <Maximize2 className="h-3 w-3" /> 맞춤
            </button>

            <div className="mx-1 h-5 w-px shrink-0 bg-slate-200" />

            {/* Font Size selector */}
            <select
              aria-label="글자 크기"
              title="글자 크기"
              value={FONT_SIZE_OPTIONS.includes(currentFontSize) ? currentFontSize : '11pt'}
              onChange={(e) => applyFontSize(e.target.value)}
              className="h-8 shrink-0 rounded-lg border border-slate-200 bg-slate-50 px-1.5 text-[11px] font-semibold text-slate-700 outline-none focus:border-blue-500"
            >
              {FONT_SIZE_OPTIONS.map((sz) => (
                <option key={sz} value={sz}>
                  {sz}
                </option>
              ))}
            </select>

            <div className="mx-1 h-5 w-px shrink-0 bg-slate-200" />

            <ToolBtn title="실행 취소" onClick={() => editor?.chain().focus().undo().run()}>
              <Undo2 className="h-4 w-4" />
            </ToolBtn>
            <ToolBtn title="다시 실행" onClick={() => editor?.chain().focus().redo().run()}>
              <Redo2 className="h-4 w-4" />
            </ToolBtn>

            <div className="mx-1 h-5 w-px shrink-0 bg-slate-200" />

            <ToolBtn
              title="제목 1"
              active={editor?.isActive('heading', { level: 1 })}
              onClick={() => editor?.chain().focus().toggleHeading({ level: 1 }).run()}
            >
              <Heading1 className="h-4 w-4" />
            </ToolBtn>
            <ToolBtn
              title="제목 2"
              active={editor?.isActive('heading', { level: 2 })}
              onClick={() => editor?.chain().focus().toggleHeading({ level: 2 }).run()}
            >
              <Heading2 className="h-4 w-4" />
            </ToolBtn>

            <div className="mx-1 h-5 w-px shrink-0 bg-slate-200" />

            <ToolBtn
              title="굵게"
              active={editor?.isActive('bold')}
              onClick={() => editor?.chain().focus().toggleBold().run()}
            >
              <Bold className="h-4 w-4" />
            </ToolBtn>
            <ToolBtn
              title="기울임"
              active={editor?.isActive('italic')}
              onClick={() => editor?.chain().focus().toggleItalic().run()}
            >
              <Italic className="h-4 w-4" />
            </ToolBtn>
            <ToolBtn
              title="밑줄"
              active={editor?.isActive('underline')}
              onClick={() => editor?.chain().focus().toggleUnderline().run()}
            >
              <UnderlineIcon className="h-4 w-4" />
            </ToolBtn>
            <ToolBtn
              title="취소선"
              active={editor?.isActive('strike')}
              onClick={() => editor?.chain().focus().toggleStrike().run()}
            >
              <Strikethrough className="h-4 w-4" />
            </ToolBtn>
            <ToolBtn
              title="형광펜"
              active={editor?.isActive('highlight')}
              onClick={() => editor?.chain().focus().toggleHighlight().run()}
            >
              <Highlighter className="h-4 w-4" />
            </ToolBtn>
            <button
              type="button"
              title="글자 색상"
              onClick={() => setShowColorPicker((v) => !v)}
              className="flex h-8 shrink-0 items-center gap-1 rounded-lg px-2 text-xs font-bold text-slate-700 hover:bg-slate-100"
            >
              <span className="underline decoration-blue-600 decoration-2">A</span>
            </button>

            <div className="mx-1 h-5 w-px shrink-0 bg-slate-200" />

            <ToolBtn
              title="왼쪽 정렬"
              active={editor?.isActive({ textAlign: 'left' })}
              onClick={() => editor?.chain().focus().setTextAlign('left').run()}
            >
              <AlignLeft className="h-4 w-4" />
            </ToolBtn>
            <ToolBtn
              title="가운데 정렬"
              active={editor?.isActive({ textAlign: 'center' })}
              onClick={() => editor?.chain().focus().setTextAlign('center').run()}
            >
              <AlignCenter className="h-4 w-4" />
            </ToolBtn>
            <ToolBtn
              title="오른쪽 정렬"
              active={editor?.isActive({ textAlign: 'right' })}
              onClick={() => editor?.chain().focus().setTextAlign('right').run()}
            >
              <AlignRight className="h-4 w-4" />
            </ToolBtn>

            <div className="mx-1 h-5 w-px shrink-0 bg-slate-200" />

            <ToolBtn
              title="글머리 기호"
              active={editor?.isActive('bulletList')}
              onClick={() => editor?.chain().focus().toggleBulletList().run()}
            >
              <List className="h-4 w-4" />
            </ToolBtn>
            <ToolBtn
              title="번호 매기기"
              active={editor?.isActive('orderedList')}
              onClick={() => editor?.chain().focus().toggleOrderedList().run()}
            >
              <ListOrdered className="h-4 w-4" />
            </ToolBtn>
            <ToolBtn
              title="표 삽입 (3x3)"
              active={inTable}
              onClick={() =>
                editor?.chain().focus().insertTable({ rows: 3, cols: 3, withHeaderRow: true }).run()
              }
            >
              <TableIcon className="h-4 w-4" />
            </ToolBtn>
            <ToolBtn title="이미지 삽입" onClick={() => imageInputRef.current?.click()}>
              <ImagePlus className="h-4 w-4" />
            </ToolBtn>
            <input
              ref={imageInputRef}
              type="file"
              accept="image/png,image/jpeg,image/gif"
              className="hidden"
              onChange={handleInsertImage}
            />
          </div>
        </div>

        {/* Word Search & Replace Bar */}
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
                      syncSearchPlugin(searchQuery, e.shiftKey ? activeMatchIdx - 1 : activeMatchIdx + 1, true);
                    } else if (e.key === 'Escape') {
                      setShowSearch(false);
                      setSearchQuery('');
                    }
                  }}
                  placeholder="문서 본문·표 단어 검색..."
                  className="h-8 w-full rounded-lg border border-slate-200 bg-slate-50 pr-2 pl-8 text-xs text-slate-900 outline-none focus:border-blue-500 focus:bg-white"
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
                  ? matchCount > 0
                    ? `${activeMatchIdx + 1} / ${matchCount}`
                    : '0건'
                  : ''}
              </span>

              <button
                type="button"
                disabled={matchCount === 0}
                onClick={() => syncSearchPlugin(searchQuery, activeMatchIdx - 1, true)}
                className="flex h-8 w-7 shrink-0 items-center justify-center rounded-lg bg-slate-100 text-slate-700 disabled:opacity-40"
                title="이전 결과"
              >
                <ChevronUp className="h-4 w-4" />
              </button>
              <button
                type="button"
                disabled={matchCount === 0}
                onClick={() => syncSearchPlugin(searchQuery, activeMatchIdx + 1, true)}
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
                  className="h-8 flex-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 text-xs text-slate-900 outline-none focus:border-blue-500 focus:bg-white"
                />
                <button
                  type="button"
                  disabled={matchCount === 0}
                  onClick={handleReplaceCurrent}
                  className="h-8 shrink-0 rounded-lg bg-blue-600 px-2.5 text-[11px] font-bold text-white disabled:opacity-40"
                >
                  바꾸기
                </button>
                <button
                  type="button"
                  disabled={matchCount === 0}
                  onClick={handleReplaceAll}
                  className="h-8 shrink-0 rounded-lg bg-slate-800 px-2.5 text-[11px] font-bold text-white disabled:opacity-40"
                >
                  모두 바꾸기
                </button>
              </div>
            )}
          </div>
        )}

        {/* Color swatch bar */}
        {showColorPicker && (
          <div className="mt-1.5 flex items-center gap-2 border-t border-slate-100 pt-1.5">
            <span className="text-xs text-slate-500">글자색:</span>
            {TEXT_COLORS.map((hex) => (
              <button
                key={hex}
                type="button"
                onClick={() => {
                  editor?.chain().focus().setColor(hex).run();
                  setShowColorPicker(false);
                }}
                className="h-6 w-6 rounded-full border border-slate-300"
                style={{ backgroundColor: hex }}
              />
            ))}
          </div>
        )}

        {/* Contextual Table controls */}
        {inTable && (
          <div className="mt-1.5 flex flex-wrap items-center gap-1.5 border-t border-slate-100 pt-1.5 text-xs">
            <span className="font-medium text-blue-700">표 편집:</span>
            <button
              type="button"
              onClick={() => editor?.chain().focus().addRowAfter().run()}
              className="flex items-center gap-0.5 rounded bg-slate-100 px-2 py-1 text-slate-700 hover:bg-slate-200"
            >
              <Plus className="h-3 w-3" /> 행 추가
            </button>
            <button
              type="button"
              onClick={() => editor?.chain().focus().addColumnAfter().run()}
              className="flex items-center gap-0.5 rounded bg-slate-100 px-2 py-1 text-slate-700 hover:bg-slate-200"
            >
              <Plus className="h-3 w-3" /> 열 추가
            </button>
            <button
              type="button"
              onClick={() => editor?.chain().focus().deleteRow().run()}
              className="rounded bg-slate-100 px-2 py-1 text-slate-700 hover:bg-slate-200"
            >
              행 삭제
            </button>
            <button
              type="button"
              onClick={() => editor?.chain().focus().deleteColumn().run()}
              className="rounded bg-slate-100 px-2 py-1 text-slate-700 hover:bg-slate-200"
            >
              열 삭제
            </button>
            <button
              type="button"
              onClick={() => editor?.chain().focus().deleteTable().run()}
              className="flex items-center gap-0.5 rounded bg-rose-50 px-2 py-1 text-rose-600 hover:bg-rose-100"
            >
              <Trash2 className="h-3 w-3" /> 표 삭제
            </button>
          </div>
        )}
      </div>

      {/* 2D Scrollable A4 Document Canvas with Pinch-to-Zoom & Authentic Proportions */}
      <div
        ref={scrollWrapRef}
        className="flex-1 overflow-auto bg-slate-200/70 p-2.5 sm:p-5"
      >
        <div
          style={{
            width: `${BASE_PAGE_WIDTH}px`,
            zoom: effectiveZoom,
          }}
          className="mx-auto min-h-[820px] rounded-xl border border-slate-300 bg-white px-6 py-6 shadow-sm"
        >
          {loading ? (
            <div className="py-16 text-center text-sm text-slate-500">Word 문서 불러오는 중...</div>
          ) : (
            <div className="word-editor-content">
              <EditorContent editor={editor} />
            </div>
          )}
        </div>
      </div>
    </div>
  );
});
