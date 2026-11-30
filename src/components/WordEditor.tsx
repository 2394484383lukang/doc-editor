import React, { useEffect, useImperativeHandle, useRef, useState } from 'react'
import { useEditor, EditorContent, type Editor } from '@tiptap/react'
import StarterKit from '@tiptap/starter-kit'
import Underline from '@tiptap/extension-underline'
import TextAlign from '@tiptap/extension-text-align'
import TextStyle from '@tiptap/extension-text-style'
import Color from '@tiptap/extension-color'
import Highlight from '@tiptap/extension-highlight'
import Table from '@tiptap/extension-table'
import TableRow from '@tiptap/extension-table-row'
import TableCell from '@tiptap/extension-table-cell'
import TableHeader from '@tiptap/extension-table-header'
import Image from '@tiptap/extension-image'
import Placeholder from '@tiptap/extension-placeholder'
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Bold,
  FileCode,
  Heading1,
  Heading2,
  Heading3,
  Highlighter,
  ImagePlus,
  Italic,
  List,
  ListOrdered,
  Minus,
  Palette,
  Printer,
  Quote,
  Redo2,
  Strikethrough,
  Table as TableIcon,
  Trash2,
  Underline as UnderlineIcon,
  Undo2,
  Rows3,
  Columns3,
} from 'lucide-react'
import { downloadBlob, ensureExtension } from '../utils/download'
import { exportHtmlToStandaloneHtml } from '../utils/wordUtils'

export interface WordEditorHandle {
  getLatestHtml: () => string
}

interface WordEditorProps {
  docId: string
  docName: string
  initialHtml: string
  onDirtyChange: (html: string) => void
  onMarkDirty: () => void
}

const TEXT_COLORS = [
  '#0F172A',
  '#475569',
  '#DC2626',
  '#EA580C',
  '#D97706',
  '#16A34A',
  '#2563EB',
  '#7C3AED',
]

const HIGHLIGHT_COLORS = [
  '#FEF08A',
  '#BBF7D0',
  '#BFDBFE',
  '#FECACA',
  '#E9D5FF',
  'transparent',
]

/**
 * Isolated toolbar so selection/format changes only re-render toolbar icons,
 * never re-rendering the heavy ProseMirror paper container.
 */
const WordToolbar: React.FC<{ editor: Editor; docName: string }> = React.memo(
  ({ editor, docName }) => {
    const imageInputRef = useRef<HTMLInputElement>(null)
    const [showColorMenu, setShowColorMenu] = useState(false)
    const [showHighlightMenu, setShowHighlightMenu] = useState(false)
    const [, setSelectionTick] = useState(0)

    useEffect(() => {
      let rafId: number | null = null
      const scheduleRefresh = () => {
        if (rafId !== null) return
        rafId = requestAnimationFrame(() => {
          rafId = null
          setSelectionTick((t) => (t + 1) & 0xffff)
        })
      }
      editor.on('selectionUpdate', scheduleRefresh)
      editor.on('transaction', scheduleRefresh)
      return () => {
        editor.off('selectionUpdate', scheduleRefresh)
        editor.off('transaction', scheduleRefresh)
        if (rafId !== null) cancelAnimationFrame(rafId)
      }
    }, [editor])

    const handleImageUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
      const file = e.target.files?.[0]
      if (!file) return
      const reader = new FileReader()
      reader.onload = () => {
        if (typeof reader.result === 'string') {
          editor.chain().focus().setImage({ src: reader.result }).run()
        }
      }
      reader.readAsDataURL(file)
      e.target.value = ''
    }

    const handleExportHtml = () => {
      const blob = exportHtmlToStandaloneHtml(editor.getHTML(), docName)
      downloadBlob(blob, ensureExtension(docName, '.html'))
    }

    const btnCls = (active = false) =>
      `p-1.5 rounded-md transition-colors text-sm flex items-center justify-center ${
        active
          ? 'bg-blue-100 text-blue-700'
          : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
      }`

    const inTable = editor.isActive('table')

    return (
      <div className="no-print bg-white border-b border-slate-200 px-4 py-2 flex flex-wrap items-center gap-1 shadow-xs z-10">
        <button
          type="button"
          onClick={() => editor.chain().focus().undo().run()}
          disabled={!editor.can().undo()}
          className={`${btnCls()} disabled:opacity-35`}
          title="撤销 (Ctrl+Z)"
        >
          <Undo2 className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().redo().run()}
          disabled={!editor.can().redo()}
          className={`${btnCls()} disabled:opacity-35`}
          title="重做 (Ctrl+Y)"
        >
          <Redo2 className="w-4 h-4" />
        </button>

        <div className="w-px h-5 bg-slate-200 mx-1" />

        <button
          type="button"
          onClick={() => editor.chain().focus().toggleHeading({ level: 1 }).run()}
          className={btnCls(editor.isActive('heading', { level: 1 }))}
          title="一级标题"
        >
          <Heading1 className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleHeading({ level: 2 }).run()}
          className={btnCls(editor.isActive('heading', { level: 2 }))}
          title="二级标题"
        >
          <Heading2 className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleHeading({ level: 3 }).run()}
          className={btnCls(editor.isActive('heading', { level: 3 }))}
          title="三级标题"
        >
          <Heading3 className="w-4 h-4" />
        </button>

        <div className="w-px h-5 bg-slate-200 mx-1" />

        <button
          type="button"
          onClick={() => editor.chain().focus().toggleBold().run()}
          className={btnCls(editor.isActive('bold'))}
          title="加粗"
        >
          <Bold className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleItalic().run()}
          className={btnCls(editor.isActive('italic'))}
          title="斜体"
        >
          <Italic className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleUnderline().run()}
          className={btnCls(editor.isActive('underline'))}
          title="下划线"
        >
          <UnderlineIcon className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleStrike().run()}
          className={btnCls(editor.isActive('strike'))}
          title="删除线"
        >
          <Strikethrough className="w-4 h-4" />
        </button>

        <div className="relative">
          <button
            type="button"
            onClick={() => {
              setShowColorMenu((v) => !v)
              setShowHighlightMenu(false)
            }}
            className={btnCls()}
            title="字体颜色"
          >
            <Palette className="w-4 h-4" />
          </button>
          {showColorMenu && (
            <div className="absolute left-0 top-9 bg-white border border-slate-200 rounded-lg shadow-lg p-2 flex items-center gap-1.5 z-30">
              {TEXT_COLORS.map((c) => (
                <button
                  key={c}
                  type="button"
                  onClick={() => {
                    editor.chain().focus().setColor(c).run()
                    setShowColorMenu(false)
                  }}
                  className="w-5 h-5 rounded-full border border-slate-300 hover:scale-110 transition-transform"
                  style={{ backgroundColor: c }}
                  title={c}
                />
              ))}
              <button
                type="button"
                onClick={() => {
                  editor.chain().focus().unsetColor().run()
                  setShowColorMenu(false)
                }}
                className="text-xs px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 hover:bg-slate-200"
              >
                默认
              </button>
            </div>
          )}
        </div>

        <div className="relative">
          <button
            type="button"
            onClick={() => {
              setShowHighlightMenu((v) => !v)
              setShowColorMenu(false)
            }}
            className={btnCls(editor.isActive('highlight'))}
            title="高亮背景"
          >
            <Highlighter className="w-4 h-4" />
          </button>
          {showHighlightMenu && (
            <div className="absolute left-0 top-9 bg-white border border-slate-200 rounded-lg shadow-lg p-2 flex items-center gap-1.5 z-30">
              {HIGHLIGHT_COLORS.map((c) => (
                <button
                  key={c}
                  type="button"
                  onClick={() => {
                    if (c === 'transparent') {
                      editor.chain().focus().unsetHighlight().run()
                    } else {
                      editor.chain().focus().toggleHighlight({ color: c }).run()
                    }
                    setShowHighlightMenu(false)
                  }}
                  className="w-5 h-5 rounded-full border border-slate-300 hover:scale-110 transition-transform flex items-center justify-center text-[10px]"
                  style={{ backgroundColor: c === 'transparent' ? '#ffffff' : c }}
                  title={c === 'transparent' ? '清除高亮' : c}
                >
                  {c === 'transparent' ? '×' : ''}
                </button>
              ))}
            </div>
          )}
        </div>

        <div className="w-px h-5 bg-slate-200 mx-1" />

        <button
          type="button"
          onClick={() => editor.chain().focus().setTextAlign('left').run()}
          className={btnCls(editor.isActive({ textAlign: 'left' }))}
          title="左对齐"
        >
          <AlignLeft className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().setTextAlign('center').run()}
          className={btnCls(editor.isActive({ textAlign: 'center' }))}
          title="居中对齐"
        >
          <AlignCenter className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().setTextAlign('right').run()}
          className={btnCls(editor.isActive({ textAlign: 'right' }))}
          title="右对齐"
        >
          <AlignRight className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().setTextAlign('justify').run()}
          className={btnCls(editor.isActive({ textAlign: 'justify' }))}
          title="两端对齐"
        >
          <AlignJustify className="w-4 h-4" />
        </button>

        <div className="w-px h-5 bg-slate-200 mx-1" />

        <button
          type="button"
          onClick={() => editor.chain().focus().toggleBulletList().run()}
          className={btnCls(editor.isActive('bulletList'))}
          title="无序列表"
        >
          <List className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleOrderedList().run()}
          className={btnCls(editor.isActive('orderedList'))}
          title="有序列表"
        >
          <ListOrdered className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().toggleBlockquote().run()}
          className={btnCls(editor.isActive('blockquote'))}
          title="引用块"
        >
          <Quote className="w-4 h-4" />
        </button>
        <button
          type="button"
          onClick={() => editor.chain().focus().setHorizontalRule().run()}
          className={btnCls()}
          title="分割线"
        >
          <Minus className="w-4 h-4" />
        </button>

        <div className="w-px h-5 bg-slate-200 mx-1" />

        <button
          type="button"
          onClick={() =>
            editor
              .chain()
              .focus()
              .insertTable({ rows: 3, cols: 3, withHeaderRow: true })
              .run()
          }
          className={btnCls(inTable)}
          title="插入 3×3 表格"
        >
          <TableIcon className="w-4 h-4" />
        </button>

        {inTable && (
          <div className="flex items-center gap-0.5 bg-blue-50 border border-blue-200 rounded-md px-1.5 py-0.5">
            <button
              type="button"
              onClick={() => editor.chain().focus().addRowAfter().run()}
              className="text-xs text-blue-700 hover:bg-blue-100 px-1.5 py-0.5 rounded flex items-center gap-1"
              title="下方插入行"
            >
              <Rows3 className="w-3.5 h-3.5" /> +行
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().addColumnAfter().run()}
              className="text-xs text-blue-700 hover:bg-blue-100 px-1.5 py-0.5 rounded flex items-center gap-1"
              title="右侧插入列"
            >
              <Columns3 className="w-3.5 h-3.5" /> +列
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().deleteRow().run()}
              className="text-xs text-slate-600 hover:bg-blue-100 px-1.5 py-0.5 rounded"
            >
              删行
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().deleteColumn().run()}
              className="text-xs text-slate-600 hover:bg-blue-100 px-1.5 py-0.5 rounded"
            >
              删列
            </button>
            <button
              type="button"
              onClick={() => editor.chain().focus().deleteTable().run()}
              className="text-xs text-red-600 hover:bg-red-100 p-1 rounded"
              title="删除表格"
            >
              <Trash2 className="w-3.5 h-3.5" />
            </button>
          </div>
        )}

        <button
          type="button"
          onClick={() => imageInputRef.current?.click()}
          className={btnCls()}
          title="插入本地图片"
        >
          <ImagePlus className="w-4 h-4" />
        </button>
        <input
          ref={imageInputRef}
          type="file"
          accept="image/*"
          className="hidden"
          onChange={handleImageUpload}
        />

        <div className="ml-auto flex items-center gap-1.5">
          <button
            type="button"
            onClick={handleExportHtml}
            className="text-xs px-2.5 py-1.5 rounded-md border border-slate-200 text-slate-600 hover:bg-slate-50 flex items-center gap-1"
            title="导出为独立 HTML 网页"
          >
            <FileCode className="w-3.5 h-3.5" />
            HTML
          </button>
          <button
            type="button"
            onClick={() => window.print()}
            className="text-xs px-2.5 py-1.5 rounded-md border border-slate-200 text-slate-600 hover:bg-slate-50 flex items-center gap-1"
            title="打印或另存为 PDF"
          >
            <Printer className="w-3.5 h-3.5" />
            打印 / PDF
          </button>
        </div>
      </div>
    )
  },
)

/**
 * Isolated status bar computing word count lazily on idle/debounce.
 */
const WordStatusBar: React.FC<{ editor: Editor }> = React.memo(({ editor }) => {
  const [counts, setCounts] = useState({ chars: 0, paragraphs: 0 })

  useEffect(() => {
    let timer: ReturnType<typeof setTimeout> | null = null

    const compute = () => {
      const text = editor.getText()
      setCounts({
        chars: text.replace(/\s+/g, '').length,
        paragraphs: text.split(/\n+/).filter((s) => s.trim().length > 0).length,
      })
    }

    compute()
    const onUpdate = () => {
      if (timer) clearTimeout(timer)
      timer = setTimeout(compute, 450)
    }

    editor.on('update', onUpdate)
    return () => {
      editor.off('update', onUpdate)
      if (timer) clearTimeout(timer)
    }
  }, [editor])

  return (
    <div className="no-print bg-white border-t border-slate-200 px-4 py-1.5 text-xs text-slate-500 flex items-center justify-between">
      <div className="flex items-center gap-4">
        <span>字数：{counts.chars}</span>
        <span>段落：{counts.paragraphs}</span>
      </div>
      <span>Word 富文本模式 · 支持导出标准 .docx</span>
    </div>
  )
})

export const WordEditor = React.memo(
  React.forwardRef<WordEditorHandle, WordEditorProps>(
    ({ docId, docName, initialHtml, onDirtyChange, onMarkDirty }, ref) => {
      const syncTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
      const dirtyNotifiedRef = useRef(false)
      const onDirtyChangeRef = useRef(onDirtyChange)
      const onMarkDirtyRef = useRef(onMarkDirty)
      onDirtyChangeRef.current = onDirtyChange
      onMarkDirtyRef.current = onMarkDirty

      const editor = useEditor(
        {
          // Critical for performance: do NOT re-render the whole WordEditor component on every ProseMirror transaction
          shouldRerenderOnTransaction: false,
          extensions: [
            StarterKit.configure({
              heading: { levels: [1, 2, 3, 4] },
            }),
            Underline,
            TextStyle,
            Color,
            Highlight.configure({ multicolor: true }),
            TextAlign.configure({
              types: ['heading', 'paragraph'],
            }),
            Table.configure({
              resizable: true,
            }),
            TableRow,
            TableHeader,
            TableCell,
            Image.configure({
              inline: false,
              allowBase64: true,
            }),
            Placeholder.configure({
              placeholder: '在此输入正文内容，或使用上方工具栏排版、插入表格与图片…',
            }),
          ],
          content: initialHtml || '<p></p>',
          editorProps: {
            attributes: {
              class: 'word-prose',
            },
          },
          onUpdate: ({ editor: ed }) => {
            if (!dirtyNotifiedRef.current) {
              dirtyNotifiedRef.current = true
              onMarkDirtyRef.current()
            }
            // Debounce expensive full-DOM HTML serialization instead of running on every keystroke
            if (syncTimerRef.current) clearTimeout(syncTimerRef.current)
            syncTimerRef.current = setTimeout(() => {
              dirtyNotifiedRef.current = false
              onDirtyChangeRef.current(ed.getHTML())
            }, 600)
          },
        },
        [docId],
      )

      useEffect(() => {
        dirtyNotifiedRef.current = false
        return () => {
          if (syncTimerRef.current) clearTimeout(syncTimerRef.current)
        }
      }, [docId])

      useImperativeHandle(
        ref,
        () => ({
          getLatestHtml: () => {
            if (syncTimerRef.current) {
              clearTimeout(syncTimerRef.current)
              syncTimerRef.current = null
            }
            dirtyNotifiedRef.current = false
            return editor ? editor.getHTML() : initialHtml
          },
        }),
        [editor, initialHtml],
      )

      if (!editor) {
        return (
          <div className="flex-1 flex items-center justify-center text-slate-400">
            正在加载 Word 编辑器…
          </div>
        )
      }

      return (
        <div className="flex-1 flex flex-col min-h-0 bg-slate-100">
          <WordToolbar editor={editor} docName={docName} />

          <div className="flex-1 overflow-y-auto py-8 px-4">
            <div className="print-paper max-w-[820px] mx-auto bg-white shadow-md border border-slate-200/80 rounded-sm px-12 py-14 min-h-[1040px]">
              <EditorContent editor={editor} />
            </div>
          </div>

          <WordStatusBar editor={editor} />
        </div>
      )
    },
  ),
)
