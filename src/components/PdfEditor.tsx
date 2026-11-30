import React, { useCallback, useEffect, useImperativeHandle, useRef, useState } from 'react'
import type * as pdfjsLib from 'pdfjs-dist'
import {
  ArrowDown,
  ArrowUp,
  Bold,
  Eraser,
  Highlighter,
  MousePointer2,
  PenLine,
  PenTool,
  Plus,
  Redo2,
  RotateCw,
  Square,
  Trash2,
  Type,
  Undo2,
  ZoomIn,
  ZoomOut,
} from 'lucide-react'
import type {
  PdfAnnotation,
  PdfEditsData,
  PdfPathAnnotation,
  PdfRectAnnotation,
  PdfTextAnnotation,
  PdfWhiteoutAnnotation,
} from '../types'
import { generateId } from '../storage/db'
import { loadPdfDocument } from '../utils/pdfUtils'
import { SignatureModal } from './SignatureModal'

export interface PdfEditorHandle {
  getLatestEdits: () => PdfEditsData
}

interface PdfEditorProps {
  docId: string
  originalFile: ArrayBuffer
  initialEdits: PdfEditsData
  onDirtyChange: (next: PdfEditsData) => void
  onMarkDirty: () => void
}

type PdfTool = 'select' | 'text' | 'whiteout' | 'pen' | 'highlight' | 'rect'
type PdfBoxAnnotation = Exclude<PdfAnnotation, PdfPathAnnotation>

function isBoxAnnotation(ann: PdfAnnotation): ann is PdfBoxAnnotation {
  return ann.type !== 'pen' && ann.type !== 'highlight'
}

const COLORS = ['#0F172A', '#DC2626', '#2563EB', '#16A34A', '#EA580C', '#FACC15']

interface PageThumbnailProps {
  pdf: pdfjsLib.PDFDocumentProxy | null
  originalPageIndex: number
  rotation: number
  annotationCount: number
  displayIndex: number
  isActive: boolean
  canDelete: boolean
  isFirst: boolean
  isLast: boolean
  onSelect: (idx: number) => void
  onRotate: (idx: number) => void
  onMoveUp: (idx: number) => void
  onMoveDown: (idx: number) => void
  onDelete: (idx: number) => void
}

const PageThumbnail: React.FC<PageThumbnailProps> = React.memo(
  ({
    pdf,
    originalPageIndex,
    rotation,
    annotationCount,
    displayIndex,
    isActive,
    canDelete,
    isFirst,
    isLast,
    onSelect,
    onRotate,
    onMoveUp,
    onMoveDown,
    onDelete,
  }) => {
    const containerRef = useRef<HTMLDivElement>(null)
    const canvasRef = useRef<HTMLCanvasElement>(null)
    const [isVisible, setIsVisible] = useState(displayIndex < 6)

    useEffect(() => {
      if (isVisible) return
      const el = containerRef.current
      if (!el) return
      const observer = new IntersectionObserver(
        (entries) => {
          if (entries.some((e) => e.isIntersecting)) {
            setIsVisible(true)
            observer.disconnect()
          }
        },
        { rootMargin: '200px' },
      )
      observer.observe(el)
      return () => observer.disconnect()
    }, [isVisible])

    useEffect(() => {
      if (!isVisible) return
      let cancelled = false
      let renderTask: pdfjsLib.RenderTask | null = null

      async function renderThumb() {
        if (!canvasRef.current) return
        if (originalPageIndex < 0) {
          const isSwapped = rotation % 180 !== 0
          const w = 140
          const h = Math.round(isSwapped ? (140 * 595) / 842 : (140 * 842) / 595)
          const canvas = canvasRef.current
          canvas.width = w
          canvas.height = h
          const ctx = canvas.getContext('2d')!
          ctx.fillStyle = '#FFFFFF'
          ctx.fillRect(0, 0, w, h)
          return
        }
        if (!pdf) return
        try {
          const page = await pdf.getPage(originalPageIndex + 1)
          if (cancelled) return
          const totalRotation = (page.rotate + rotation) % 360
          const baseViewport = page.getViewport({ scale: 1, rotation: totalRotation })
          const scale = 140 / baseViewport.width
          const viewport = page.getViewport({ scale, rotation: totalRotation })
          const canvas = canvasRef.current
          if (!canvas || cancelled) return
          canvas.width = Math.max(1, Math.round(viewport.width))
          canvas.height = Math.max(1, Math.round(viewport.height))
          const ctx = canvas.getContext('2d')!
          ctx.clearRect(0, 0, canvas.width, canvas.height)
          renderTask = page.render({ canvasContext: ctx, viewport })
          await renderTask.promise
        } catch {
          // Ignore cancelled render errors
        }
      }

      renderThumb()
      return () => {
        cancelled = true
        renderTask?.cancel()
      }
    }, [pdf, originalPageIndex, rotation, isVisible])

    return (
      <div
        ref={containerRef}
        onClick={() => onSelect(displayIndex)}
        className={`group rounded-lg p-2 cursor-pointer border transition-all ${
          isActive
            ? 'bg-rose-50/80 border-rose-400 shadow-xs'
            : 'bg-white border-slate-200 hover:border-slate-300'
        }`}
      >
        <div className="bg-slate-100 rounded overflow-hidden flex items-center justify-center min-h-[100px] relative">
          <canvas ref={canvasRef} className="max-w-full h-auto block shadow-xs" />
          {annotationCount > 0 && (
            <span className="absolute top-1 right-1 bg-rose-600 text-white text-[10px] font-semibold px-1.5 py-0.5 rounded-full">
              {annotationCount}
            </span>
          )}
        </div>

        <div className="mt-2 flex items-center justify-between">
          <span className={`text-xs font-medium ${isActive ? 'text-rose-700' : 'text-slate-600'}`}>
            第 {displayIndex + 1} 页
          </span>
          <div className="flex items-center gap-0.5" onClick={(e) => e.stopPropagation()}>
            <button
              type="button"
              onClick={() => onRotate(displayIndex)}
              className="p-1 rounded hover:bg-slate-200 text-slate-500 hover:text-slate-800"
              title="顺时针旋转 90°"
            >
              <RotateCw className="w-3 h-3" />
            </button>
            <button
              type="button"
              disabled={isFirst}
              onClick={() => onMoveUp(displayIndex)}
              className="p-1 rounded hover:bg-slate-200 text-slate-500 hover:text-slate-800 disabled:opacity-30"
              title="上移一页"
            >
              <ArrowUp className="w-3 h-3" />
            </button>
            <button
              type="button"
              disabled={isLast}
              onClick={() => onMoveDown(displayIndex)}
              className="p-1 rounded hover:bg-slate-200 text-slate-500 hover:text-slate-800 disabled:opacity-30"
              title="下移一页"
            >
              <ArrowDown className="w-3 h-3" />
            </button>
            <button
              type="button"
              disabled={!canDelete}
              onClick={() => onDelete(displayIndex)}
              className="p-1 rounded hover:bg-red-100 text-slate-500 hover:text-red-600 disabled:opacity-30"
              title="删除此页"
            >
              <Trash2 className="w-3 h-3" />
            </button>
          </div>
        </div>
      </div>
    )
  },
)

/**
 * Uncontrolled text editor overlay: ZERO React re-renders per keystroke,
 * full native Chinese IME performance, auto-expands height on multiline input,
 * and commits cleanly once on blur / Escape / parent flush.
 */
interface InlinePdfTextareaProps {
  annId: string
  initialText: string
  fontSize: number
  color: string
  bold?: boolean
  onRegisterFlush: (flushFn: (() => string) | null, prevFn?: (() => string) | null) => void
  onCommit: (annId: string, text: string) => void
  onDone: () => void
}

const InlinePdfTextarea: React.FC<InlinePdfTextareaProps> = React.memo(
  ({ annId, initialText, fontSize, color, bold, onRegisterFlush, onCommit, onDone }) => {
    const textareaRef = useRef<HTMLTextAreaElement>(null)
    const committedRef = useRef(false)
    const onCommitRef = useRef(onCommit)
    onCommitRef.current = onCommit

    const commitOnce = useCallback(() => {
      if (committedRef.current) return
      committedRef.current = true
      const text = textareaRef.current?.value ?? initialText
      onCommitRef.current(annId, text)
    }, [annId, initialText])

    useEffect(() => {
      const flushFn = () => {
        const text = textareaRef.current?.value ?? initialText
        commitOnce()
        return text
      }
      onRegisterFlush(flushFn)
      const raf = requestAnimationFrame(() => {
        const el = textareaRef.current
        if (!el) return
        el.focus()
        const len = el.value.length
        el.setSelectionRange(len, len)
      })
      return () => {
        cancelAnimationFrame(raf)
        onRegisterFlush(null, flushFn)
      }
    }, [commitOnce, initialText, onRegisterFlush])

    return (
      <textarea
        ref={textareaRef}
        defaultValue={initialText}
        placeholder="输入文字…"
        onPointerDown={(e) => e.stopPropagation()}
        onMouseDown={(e) => e.stopPropagation()}
        onKeyDown={(e) => {
          if (e.key === 'Escape') {
            e.preventDefault()
            e.stopPropagation()
            commitOnce()
            onDone()
          }
        }}
        onBlur={() => {
          commitOnce()
          onDone()
        }}
        style={{
          fontSize,
          color,
          fontWeight: bold ? 700 : 400,
          lineHeight: 1.35,
        }}
        className="w-full h-full bg-white/85 outline-none resize-none p-1 overflow-auto select-text placeholder:text-slate-400"
      />
    )
  },
)

export const PdfEditor = React.memo(
  React.forwardRef<PdfEditorHandle, PdfEditorProps>(
    ({ docId, originalFile, initialEdits, onDirtyChange, onMarkDirty }, ref) => {
      const [edits, setEdits] = useState<PdfEditsData>(initialEdits)
      const [pdfDoc, setPdfDoc] = useState<pdfjsLib.PDFDocumentProxy | null>(null)
      const [loadingPdf, setLoadingPdf] = useState(true)
      const [pdfError, setPdfError] = useState<string | null>(null)
      const [activePageIdx, setActivePageIdx] = useState(0)
      const [zoom, setZoom] = useState(1.0)
      const [tool, setTool] = useState<PdfTool>('select')
      const [color, setColor] = useState('#DC2626')
      const [fontSize, setFontSize] = useState(18)
      const [textBold, setTextBold] = useState(false)
      const [strokeWidth, setStrokeWidth] = useState(3)
      const [selectedAnnId, setSelectedAnnId] = useState<string | null>(null)
      const [editingTextId, setEditingTextId] = useState<string | null>(null)
      const [showSignatureModal, setShowSignatureModal] = useState(false)
      const [pageSize, setPageSize] = useState({ width: 760, height: 1075 })
      const [undoStack, setUndoStack] = useState<PdfEditsData[]>([])
      const [redoStack, setRedoStack] = useState<PdfEditsData[]>([])

      const mainCanvasRef = useRef<HTMLCanvasElement>(null)
      const overlayRef = useRef<HTMLDivElement>(null)
      const draftPathSvgRef = useRef<SVGPathElement>(null)
      const draftBoxDivRef = useRef<HTMLDivElement>(null)
      const boxElemMapRef = useRef<Map<string, HTMLDivElement>>(new Map())
      const flushActiveTextRef = useRef<(() => string) | null>(null)

      const editsRef = useRef(edits)
      editsRef.current = edits
      const pageSizeRef = useRef(pageSize)
      pageSizeRef.current = pageSize

      const draftPointsRef = useRef<Array<{ x: number; y: number }>>([])
      const draftBoxCoordsRef = useRef<{
        x: number
        y: number
        width: number
        height: number
      } | null>(null)
      const dragStartRef = useRef<{ x: number; y: number } | null>(null)

      const interactionRef = useRef<{
        mode: 'move' | 'resize'
        annId: string
        el: HTMLDivElement | null
        startMouseX: number
        startMouseY: number
        origX: number
        origY: number
        origW: number
        origH: number
        latestX: number
        latestY: number
        latestW: number
        latestH: number
      } | null>(null)

      const syncTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
      const dirtyNotifiedRef = useRef(false)
      const onDirtyChangeRef = useRef(onDirtyChange)
      const onMarkDirtyRef = useRef(onMarkDirty)
      onDirtyChangeRef.current = onDirtyChange
      onMarkDirtyRef.current = onMarkDirty

      useEffect(() => {
        setEdits(initialEdits)
        setActivePageIdx(0)
        setSelectedAnnId(null)
        setEditingTextId(null)
        setUndoStack([])
        setRedoStack([])
        dirtyNotifiedRef.current = false
        return () => {
          if (syncTimerRef.current) clearTimeout(syncTimerRef.current)
        }
      }, [docId])

      const scheduleParentSync = useCallback((next: PdfEditsData) => {
        if (!dirtyNotifiedRef.current) {
          dirtyNotifiedRef.current = true
          onMarkDirtyRef.current()
        }
        if (syncTimerRef.current) clearTimeout(syncTimerRef.current)
        syncTimerRef.current = setTimeout(() => {
          dirtyNotifiedRef.current = false
          onDirtyChangeRef.current(next)
        }, 500)
      }, [])

      useImperativeHandle(
        ref,
        () => ({
          getLatestEdits: () => {
            if (syncTimerRef.current) {
              clearTimeout(syncTimerRef.current)
              syncTimerRef.current = null
            }
            dirtyNotifiedRef.current = false
            // Flush active inline text box synchronously before returning latest edits
            if (flushActiveTextRef.current) {
              flushActiveTextRef.current()
            }
            return editsRef.current
          },
        }),
        [],
      )

      // Load PDF document from ArrayBuffer
      useEffect(() => {
        let active = true
        let loaded: pdfjsLib.PDFDocumentProxy | null = null
        setLoadingPdf(true)
        setPdfError(null)

        loadPdfDocument(originalFile)
          .then((doc) => {
            if (!active) {
              doc.destroy()
              return
            }
            loaded = doc
            setPdfDoc(doc)
            setLoadingPdf(false)
          })
          .catch((err) => {
            if (!active) return
            setPdfError(err instanceof Error ? err.message : 'PDF 文件解析失败')
            setLoadingPdf(false)
          })

        return () => {
          active = false
          loaded?.destroy()
        }
      }, [originalFile])

      const safePageIdx = Math.min(activePageIdx, Math.max(0, edits.pages.length - 1))
      const currentPage = edits.pages[safePageIdx]

      // Render active page on high-DPI canvas
      useEffect(() => {
        let cancelled = false
        let renderTask: pdfjsLib.RenderTask | null = null

        async function renderPage() {
          if (!currentPage || !mainCanvasRef.current) return
          if (currentPage.originalPageIndex < 0) {
            const isSwapped = currentPage.rotation % 180 !== 0
            const baseW = isSwapped ? 842 : 595
            const baseH = isSwapped ? 595 : 842
            const targetCssWidth = Math.round(780 * zoom)
            const targetCssHeight = Math.round((targetCssWidth * baseH) / baseW)
            const dpr = Math.min(window.devicePixelRatio || 1, 2)
            const canvas = mainCanvasRef.current
            canvas.width = Math.max(1, Math.round(targetCssWidth * dpr))
            canvas.height = Math.max(1, Math.round(targetCssHeight * dpr))
            setPageSize({ width: targetCssWidth, height: targetCssHeight })
            const ctx = canvas.getContext('2d')!
            ctx.fillStyle = '#FFFFFF'
            ctx.fillRect(0, 0, canvas.width, canvas.height)
            return
          }
          if (!pdfDoc) return
          try {
            const page = await pdfDoc.getPage(currentPage.originalPageIndex + 1)
            if (cancelled) return
            const totalRotation = (page.rotate + currentPage.rotation) % 360
            const unscaled = page.getViewport({ scale: 1, rotation: totalRotation })
            const targetCssWidth = Math.round(780 * zoom)
            const cssScale = targetCssWidth / unscaled.width
            const targetCssHeight = Math.round(unscaled.height * cssScale)

            const dpr = Math.min(window.devicePixelRatio || 1, 2)
            const viewport = page.getViewport({
              scale: cssScale * dpr,
              rotation: totalRotation,
            })

            const canvas = mainCanvasRef.current
            if (!canvas || cancelled) return
            canvas.width = Math.max(1, Math.round(viewport.width))
            canvas.height = Math.max(1, Math.round(viewport.height))
            setPageSize({ width: targetCssWidth, height: targetCssHeight })

            const ctx = canvas.getContext('2d')!
            ctx.clearRect(0, 0, canvas.width, canvas.height)
            renderTask = page.render({ canvasContext: ctx, viewport })
            await renderTask.promise
          } catch {
            // Ignore cancelled renders
          }
        }

        renderPage()
        return () => {
          cancelled = true
          renderTask?.cancel()
        }
      }, [pdfDoc, currentPage?.originalPageIndex, currentPage?.rotation, zoom])

      const pushEdits = useCallback(
        (updater: (prev: PdfEditsData) => PdfEditsData, recordHistory = true) => {
          const prev = editsRef.current
          const next = updater(prev)
          if (next === prev) return
          if (recordHistory) {
            setUndoStack((s) => [...s.slice(-29), prev])
            setRedoStack([])
          }
          editsRef.current = next
          setEdits(next)
          scheduleParentSync(next)
        },
        [scheduleParentSync],
      )

      const handleUndo = useCallback(() => {
        if (undoStack.length === 0) return
        const prev = undoStack[undoStack.length - 1]
        setUndoStack((s) => s.slice(0, -1))
        setRedoStack((s) => [...s, editsRef.current])
        editsRef.current = prev
        setEdits(prev)
        scheduleParentSync(prev)
      }, [undoStack, scheduleParentSync])

      const handleRedo = useCallback(() => {
        if (redoStack.length === 0) return
        const next = redoStack[redoStack.length - 1]
        setRedoStack((s) => s.slice(0, -1))
        setUndoStack((s) => [...s, editsRef.current])
        editsRef.current = next
        setEdits(next)
        scheduleParentSync(next)
      }, [redoStack, scheduleParentSync])

      const updateCurrentPageAnnotations = useCallback(
        (updater: (anns: PdfAnnotation[]) => PdfAnnotation[], recordHistory = true) => {
          pushEdits(
            (prev) => ({
              ...prev,
              pages: prev.pages.map((p, i) =>
                i === safePageIdx ? { ...p, annotations: updater(p.annotations) } : p,
              ),
            }),
            recordHistory,
          )
        },
        [pushEdits, safePageIdx],
      )

      const deleteSelectedAnnotation = useCallback(() => {
        if (!selectedAnnId) return
        updateCurrentPageAnnotations((anns) => anns.filter((a) => a.id !== selectedAnnId))
        setSelectedAnnId(null)
        setEditingTextId(null)
      }, [selectedAnnId, updateCurrentPageAnnotations])

      // Keyboard shortcuts
      useEffect(() => {
        const onKeyDown = (e: KeyboardEvent) => {
          if (editingTextId) return
          if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'z') {
            e.preventDefault()
            if (e.shiftKey) handleRedo()
            else handleUndo()
          } else if ((e.key === 'Delete' || e.key === 'Backspace') && selectedAnnId) {
            const activeTag = document.activeElement?.tagName.toLowerCase()
            if (activeTag === 'input' || activeTag === 'textarea') return
            e.preventDefault()
            deleteSelectedAnnotation()
          }
        }
        window.addEventListener('keydown', onKeyDown)
        return () => window.removeEventListener('keydown', onKeyDown)
      }, [editingTextId, selectedAnnId, handleUndo, handleRedo, deleteSelectedAnnotation])

      const getNormalizedPoint = (e: React.PointerEvent | PointerEvent) => {
        const rect = overlayRef.current!.getBoundingClientRect()
        return {
          x: Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width)),
          y: Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height)),
        }
      }

      const handleCommitTextAnnotation = useCallback(
        (annId: string, text: string) => {
          const trimmed = text.trim()
          updateCurrentPageAnnotations((anns) => {
            const target = anns.find((a) => a.id === annId)
            if (!target || target.type !== 'text') return anns
            if (!trimmed) {
              // Remove empty text boxes instead of leaving invisible placeholders
              return anns.filter((a) => a.id !== annId)
            }
            if (target.text === text) return anns
            return anns.map((a) => (a.id === annId ? { ...a, text } : a))
          }, true)
        },
        [updateCurrentPageAnnotations],
      )

      const handleRegisterFlush = useCallback(
        (fn: (() => string) | null, prevFn?: (() => string) | null) => {
          if (fn === null) {
            if (!prevFn || flushActiveTextRef.current === prevFn) {
              flushActiveTextRef.current = null
            }
          } else {
            flushActiveTextRef.current = fn
          }
        },
        [],
      )

      const handleDoneEditingText = useCallback(() => {
        setEditingTextId(null)
      }, [])

      const handleOverlayPointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
        if (e.target !== overlayRef.current) return

        // Flush any currently active text input before proceeding
        if (flushActiveTextRef.current) {
          flushActiveTextRef.current()
        }

        if (tool === 'select') {
          setSelectedAnnId(null)
          setEditingTextId(null)
          return
        }

        const pt = getNormalizedPoint(e)

        if (tool === 'text') {
          // Prevent browser from stealing focus back from the newly mounted <textarea>
          e.preventDefault()
          const newAnn: PdfTextAnnotation = {
            id: generateId('txt'),
            type: 'text',
            x: Math.min(0.72, pt.x),
            y: Math.min(0.9, pt.y),
            width: 0.28,
            height: 0.065,
            text: '',
            fontSize,
            color,
            bold: textBold,
            bgColor: 'transparent',
          }
          // Stay in 'text' tool mode so user can click anywhere to create multiple text boxes!
          updateCurrentPageAnnotations((anns) => [...anns, newAnn], false)
          setSelectedAnnId(newAnn.id)
          setEditingTextId(newAnn.id)
          return
        }

        setSelectedAnnId(null)
        setEditingTextId(null)

        e.currentTarget.setPointerCapture(e.pointerId)
        dragStartRef.current = pt

        if (tool === 'pen' || tool === 'highlight') {
          draftPointsRef.current = [pt]
          const pathEl = draftPathSvgRef.current
          if (pathEl) {
            const { width, height } = pageSizeRef.current
            pathEl.setAttribute('d', `M ${pt.x * width} ${pt.y * height}`)
            pathEl.setAttribute('stroke', tool === 'highlight' ? '#FACC15' : color)
            pathEl.setAttribute(
              'stroke-width',
              String((tool === 'highlight' ? 18 : strokeWidth) * (width / 800)),
            )
            pathEl.setAttribute('stroke-opacity', tool === 'highlight' ? '0.35' : '1')
            pathEl.style.display = 'block'
          }
        } else if (tool === 'whiteout' || tool === 'rect') {
          draftBoxCoordsRef.current = { x: pt.x, y: pt.y, width: 0, height: 0 }
          const boxEl = draftBoxDivRef.current
          if (boxEl) {
            boxEl.style.display = 'block'
            boxEl.style.left = `${pt.x * 100}%`
            boxEl.style.top = `${pt.y * 100}%`
            boxEl.style.width = '0%'
            boxEl.style.height = '0%'
            boxEl.style.backgroundColor =
              tool === 'whiteout' ? 'rgba(255,255,255,0.9)' : 'transparent'
            boxEl.style.border =
              tool === 'whiteout' ? '1px dashed #64748B' : `${strokeWidth}px solid ${color}`
          }
        }
      }

      const handleOverlayPointerMove = (e: React.PointerEvent<HTMLDivElement>) => {
        if (!dragStartRef.current) return
        const pt = getNormalizedPoint(e)

        // Direct DOM update during drawing — ZERO React re-renders per pointermove!
        if (tool === 'pen' || tool === 'highlight') {
          const pts = draftPointsRef.current
          const last = pts[pts.length - 1]
          if (!last || Math.hypot(pt.x - last.x, pt.y - last.y) > 0.002) {
            pts.push(pt)
            const pathEl = draftPathSvgRef.current
            if (pathEl) {
              const { width, height } = pageSizeRef.current
              const curD = pathEl.getAttribute('d') || ''
              pathEl.setAttribute('d', `${curD} L ${pt.x * width} ${pt.y * height}`)
            }
          }
        } else if (tool === 'whiteout' || tool === 'rect') {
          const start = dragStartRef.current
          const box = {
            x: Math.min(start.x, pt.x),
            y: Math.min(start.y, pt.y),
            width: Math.abs(pt.x - start.x),
            height: Math.abs(pt.y - start.y),
          }
          draftBoxCoordsRef.current = box
          const boxEl = draftBoxDivRef.current
          if (boxEl) {
            boxEl.style.left = `${box.x * 100}%`
            boxEl.style.top = `${box.y * 100}%`
            boxEl.style.width = `${box.width * 100}%`
            boxEl.style.height = `${box.height * 100}%`
          }
        }
      }

      const handleOverlayPointerUp = () => {
        if (!dragStartRef.current) return
        dragStartRef.current = null

        if (draftPathSvgRef.current) {
          draftPathSvgRef.current.style.display = 'none'
          draftPathSvgRef.current.setAttribute('d', '')
        }
        if (draftBoxDivRef.current) {
          draftBoxDivRef.current.style.display = 'none'
        }

        const pts = draftPointsRef.current
        const box = draftBoxCoordsRef.current
        draftPointsRef.current = []
        draftBoxCoordsRef.current = null

        if ((tool === 'pen' || tool === 'highlight') && pts.length > 1) {
          const newPath: PdfPathAnnotation = {
            id: generateId('path'),
            type: tool,
            points: pts,
            color: tool === 'highlight' ? '#FACC15' : color,
            strokeWidth: tool === 'highlight' ? 18 : strokeWidth,
          }
          updateCurrentPageAnnotations((anns) => [...anns, newPath])
        } else if (tool === 'whiteout' && box && box.width > 0.008 && box.height > 0.008) {
          const newWhiteout: PdfWhiteoutAnnotation = {
            id: generateId('wo'),
            type: 'whiteout',
            ...box,
            fillColor: '#FFFFFF',
          }
          updateCurrentPageAnnotations((anns) => [...anns, newWhiteout])
          setSelectedAnnId(newWhiteout.id)
        } else if (tool === 'rect' && box && box.width > 0.008 && box.height > 0.008) {
          const newRect: PdfRectAnnotation = {
            id: generateId('rect'),
            type: 'rect',
            ...box,
            strokeColor: color,
            strokeWidth,
          }
          updateCurrentPageAnnotations((anns) => [...anns, newRect])
          setSelectedAnnId(newRect.id)
        }
      }

      // Direct-DOM Move / Resize — ZERO React re-renders during drag, commits ONCE on pointerup
      useEffect(() => {
        const onMove = (e: PointerEvent) => {
          const inter = interactionRef.current
          if (!inter || !overlayRef.current) return
          const rect = overlayRef.current.getBoundingClientRect()
          const dx = (e.clientX - inter.startMouseX) / rect.width
          const dy = (e.clientY - inter.startMouseY) / rect.height

          if (inter.mode === 'move') {
            inter.latestX = Math.max(0, Math.min(1 - inter.origW, inter.origX + dx))
            inter.latestY = Math.max(0, Math.min(1 - inter.origH, inter.origY + dy))
            if (inter.el) {
              inter.el.style.left = `${inter.latestX * 100}%`
              inter.el.style.top = `${inter.latestY * 100}%`
            }
          } else {
            inter.latestW = Math.max(0.03, Math.min(1 - inter.origX, inter.origW + dx))
            inter.latestH = Math.max(0.02, Math.min(1 - inter.origY, inter.origH + dy))
            if (inter.el) {
              inter.el.style.width = `${inter.latestW * 100}%`
              inter.el.style.height = `${inter.latestH * 100}%`
            }
          }
        }

        const onUp = () => {
          const inter = interactionRef.current
          if (!inter) return
          interactionRef.current = null

          if (
            inter.latestX !== inter.origX ||
            inter.latestY !== inter.origY ||
            inter.latestW !== inter.origW ||
            inter.latestH !== inter.origH
          ) {
            updateCurrentPageAnnotations(
              (anns) =>
                anns.map((ann) => {
                  if (ann.id !== inter.annId || !isBoxAnnotation(ann)) return ann
                  return {
                    ...ann,
                    x: inter.latestX,
                    y: inter.latestY,
                    width: inter.latestW,
                    height: inter.latestH,
                  }
                }),
              true,
            )
          }
        }

        window.addEventListener('pointermove', onMove)
        window.addEventListener('pointerup', onUp)
        return () => {
          window.removeEventListener('pointermove', onMove)
          window.removeEventListener('pointerup', onUp)
        }
      }, [updateCurrentPageAnnotations])

      const startBoxInteraction = (
        e: React.PointerEvent,
        ann: PdfBoxAnnotation,
        mode: 'move' | 'resize',
      ) => {
        e.stopPropagation()
        setSelectedAnnId(ann.id)
        interactionRef.current = {
          mode,
          annId: ann.id,
          el: boxElemMapRef.current.get(ann.id) ?? null,
          startMouseX: e.clientX,
          startMouseY: e.clientY,
          origX: ann.x,
          origY: ann.y,
          origW: ann.width,
          origH: ann.height,
          latestX: ann.x,
          latestY: ann.y,
          latestW: ann.width,
          latestH: ann.height,
        }
      }

      const handleInsertSignature = (dataUrl: string, aspectRatio: number) => {
        const w = 0.24
        const pageAspect = pageSize.width / Math.max(1, pageSize.height)
        const h = Math.min(0.28, (w * pageAspect) / Math.max(0.3, aspectRatio))
        const newImg: PdfAnnotation = {
          id: generateId('img'),
          type: 'image',
          x: 0.38,
          y: 0.72,
          width: w,
          height: h,
          dataUrl,
        }
        updateCurrentPageAnnotations((anns) => [...anns, newImg])
        setSelectedAnnId(newImg.id)
        setTool('select')
        setShowSignatureModal(false)
      }

      // Stable page management callbacks for React.memo thumbnails
      const handleSelectPage = useCallback((idx: number) => {
        setActivePageIdx(idx)
        setSelectedAnnId(null)
        setEditingTextId(null)
      }, [])

      const handleRotatePage = useCallback(
        (idx: number) => {
          pushEdits((prev) => ({
            ...prev,
            pages: prev.pages.map((p, i) =>
              i === idx ? { ...p, rotation: (p.rotation + 90) % 360 } : p,
            ),
          }))
        },
        [pushEdits],
      )

      const handleMovePageUp = useCallback(
        (idx: number) => {
          if (idx <= 0) return
          pushEdits((prev) => {
            const next = [...prev.pages]
            const [item] = next.splice(idx, 1)
            next.splice(idx - 1, 0, item)
            return { ...prev, pages: next }
          })
          setActivePageIdx(idx - 1)
        },
        [pushEdits],
      )

      const handleMovePageDown = useCallback(
        (idx: number) => {
          pushEdits((prev) => {
            if (idx >= prev.pages.length - 1) return prev
            const next = [...prev.pages]
            const [item] = next.splice(idx, 1)
            next.splice(idx + 1, 0, item)
            return { ...prev, pages: next }
          })
          setActivePageIdx((cur) => Math.min(cur + 1, editsRef.current.pages.length - 1))
        },
        [pushEdits],
      )

      const handleDeletePage = useCallback(
        (idx: number) => {
          pushEdits((prev) => {
            if (prev.pages.length <= 1) return prev
            return {
              ...prev,
              pages: prev.pages.filter((_, i) => i !== idx),
            }
          })
          setActivePageIdx((cur) => Math.min(cur, Math.max(0, editsRef.current.pages.length - 2)))
        },
        [pushEdits],
      )

      const handleAddBlankPage = useCallback(() => {
        const newIndex = editsRef.current.pages.length
        pushEdits((prev) => ({
          ...prev,
          pages: [
            ...prev.pages,
            {
              id: generateId('page'),
              originalPageIndex: -1,
              rotation: 0,
              annotations: [],
            },
          ],
        }))
        setActivePageIdx(newIndex)
        setSelectedAnnId(null)
        setEditingTextId(null)
      }, [pushEdits])

      const selectedAnn = currentPage?.annotations.find((a) => a.id === selectedAnnId)

      const toolBtn = (active: boolean) =>
        `px-2.5 py-1.5 rounded-md text-xs font-medium flex items-center gap-1.5 transition-colors ${
          active
            ? 'bg-rose-100 text-rose-700 ring-1 ring-rose-300'
            : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
        }`

      if (pdfError) {
        return (
          <div className="flex-1 flex items-center justify-center bg-slate-100 p-8">
            <div className="bg-white border border-red-200 rounded-xl p-6 max-w-md text-center shadow-xs">
              <p className="text-red-600 font-semibold mb-1">无法解析该 PDF 文件</p>
              <p className="text-xs text-slate-500">{pdfError}</p>
            </div>
          </div>
        )
      }

      return (
        <div className="flex-1 flex flex-col min-h-0 bg-slate-100">
          {/* PDF Toolbar */}
          <div className="bg-white border-b border-slate-200 px-4 py-2 flex flex-wrap items-center gap-1.5 z-20">
            <button
              type="button"
              onClick={handleUndo}
              disabled={undoStack.length === 0}
              className="p-1.5 rounded-md text-slate-600 hover:bg-slate-100 disabled:opacity-35"
              title="撤销 (Ctrl+Z)"
            >
              <Undo2 className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={handleRedo}
              disabled={redoStack.length === 0}
              className="p-1.5 rounded-md text-slate-600 hover:bg-slate-100 disabled:opacity-35"
              title="重做 (Ctrl+Shift+Z)"
            >
              <Redo2 className="w-4 h-4" />
            </button>

            <div className="w-px h-5 bg-slate-200 mx-1" />

            <button
              type="button"
              onClick={() => setTool('select')}
              className={toolBtn(tool === 'select')}
            >
              <MousePointer2 className="w-3.5 h-3.5" /> 选择
            </button>
            <button
              type="button"
              onClick={() => setTool('text')}
              className={toolBtn(tool === 'text')}
            >
              <Type className="w-3.5 h-3.5" /> 文字
            </button>
            <button
              type="button"
              onClick={() => setTool('whiteout')}
              className={toolBtn(tool === 'whiteout')}
              title="拖拽涂白原内容，再叠加文字实现改字"
            >
              <Eraser className="w-3.5 h-3.5" /> 涂白遮盖
            </button>
            <button
              type="button"
              onClick={() => setTool('pen')}
              className={toolBtn(tool === 'pen')}
            >
              <PenTool className="w-3.5 h-3.5" /> 画笔
            </button>
            <button
              type="button"
              onClick={() => setTool('highlight')}
              className={toolBtn(tool === 'highlight')}
            >
              <Highlighter className="w-3.5 h-3.5" /> 荧光笔
            </button>
            <button
              type="button"
              onClick={() => setTool('rect')}
              className={toolBtn(tool === 'rect')}
            >
              <Square className="w-3.5 h-3.5" /> 矩形框
            </button>
            <button
              type="button"
              onClick={() => setShowSignatureModal(true)}
              className={toolBtn(false)}
            >
              <PenLine className="w-3.5 h-3.5" /> 签名 / 印章
            </button>

            <div className="w-px h-5 bg-slate-200 mx-1" />

            <div className="flex items-center gap-1">
              {COLORS.map((c) => (
                <button
                  key={c}
                  type="button"
                  onClick={() => {
                    setColor(c)
                    if (selectedAnn && selectedAnn.type === 'text') {
                      updateCurrentPageAnnotations((anns) =>
                        anns.map((a) => (a.id === selectedAnn.id ? { ...a, color: c } : a)),
                      )
                    } else if (selectedAnn && selectedAnn.type === 'rect') {
                      updateCurrentPageAnnotations((anns) =>
                        anns.map((a) => (a.id === selectedAnn.id ? { ...a, strokeColor: c } : a)),
                      )
                    }
                  }}
                  className={`w-4 h-4 rounded-full border transition-transform ${
                    color === c
                      ? 'scale-125 ring-2 ring-offset-1 ring-rose-400 border-white'
                      : 'border-slate-300'
                  }`}
                  style={{ backgroundColor: c }}
                />
              ))}
            </div>

            {(tool === 'text' || selectedAnn?.type === 'text') && (
              <div className="flex items-center gap-1 ml-1">
                <select
                  value={selectedAnn?.type === 'text' ? selectedAnn.fontSize : fontSize}
                  onChange={(e) => {
                    const sz = Number(e.target.value)
                    setFontSize(sz)
                    if (selectedAnn?.type === 'text') {
                      updateCurrentPageAnnotations((anns) =>
                        anns.map((a) => (a.id === selectedAnn.id ? { ...a, fontSize: sz } : a)),
                      )
                    }
                  }}
                  className="text-xs border border-slate-200 rounded px-1.5 py-1 bg-white text-slate-700"
                >
                  {[12, 14, 16, 18, 22, 26, 32, 40].map((s) => (
                    <option key={s} value={s}>
                      {s}px
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  onClick={() => {
                    const nextBold = selectedAnn?.type === 'text' ? !selectedAnn.bold : !textBold
                    setTextBold(nextBold)
                    if (selectedAnn?.type === 'text') {
                      updateCurrentPageAnnotations((anns) =>
                        anns.map((a) => (a.id === selectedAnn.id ? { ...a, bold: nextBold } : a)),
                      )
                    }
                  }}
                  className={toolBtn(selectedAnn?.type === 'text' ? !!selectedAnn.bold : textBold)}
                  title="文字加粗"
                >
                  <Bold className="w-3.5 h-3.5" />
                </button>
              </div>
            )}

            {(tool === 'pen' || tool === 'rect') && (
              <select
                value={strokeWidth}
                onChange={(e) => setStrokeWidth(Number(e.target.value))}
                className="text-xs border border-slate-200 rounded px-1.5 py-1 bg-white text-slate-700 ml-1"
                title="线条粗细"
              >
                <option value={2}>细线</option>
                <option value={4}>中等</option>
                <option value={7}>粗线</option>
              </select>
            )}

            {selectedAnnId && (
              <button
                type="button"
                onClick={deleteSelectedAnnotation}
                className="ml-1 px-2 py-1.5 rounded-md text-xs bg-red-50 text-red-600 hover:bg-red-100 flex items-center gap-1"
                title="删除选中标注 (Delete)"
              >
                <Trash2 className="w-3.5 h-3.5" /> 删除选中
              </button>
            )}

            <div className="ml-auto flex items-center gap-1">
              <button
                type="button"
                onClick={() => setZoom((z) => Math.max(0.5, Number((z - 0.15).toFixed(2))))}
                className="p-1.5 rounded-md text-slate-600 hover:bg-slate-100"
                title="缩小"
              >
                <ZoomOut className="w-4 h-4" />
              </button>
              <span className="text-xs font-medium text-slate-600 w-12 text-center">
                {Math.round(zoom * 100)}%
              </span>
              <button
                type="button"
                onClick={() => setZoom((z) => Math.min(2.0, Number((z + 0.15).toFixed(2))))}
                className="p-1.5 rounded-md text-slate-600 hover:bg-slate-100"
                title="放大"
              >
                <ZoomIn className="w-4 h-4" />
              </button>
            </div>
          </div>

          {/* Body */}
          <div className="flex-1 flex min-h-0">
            {/* Page Sidebar */}
            <aside className="w-52 bg-slate-50 border-r border-slate-200 flex flex-col min-h-0 shrink-0">
              <div className="px-3 py-2.5 border-b border-slate-200 text-xs font-semibold text-slate-600 flex items-center justify-between">
                <span>页面管理</span>
                <span className="text-slate-400 font-normal">共 {edits.pages.length} 页</span>
              </div>
              <div className="flex-1 overflow-y-auto p-3 space-y-3">
                {edits.pages.map((p, idx) => (
                  <PageThumbnail
                    key={p.id}
                    pdf={pdfDoc}
                    originalPageIndex={p.originalPageIndex}
                    rotation={p.rotation}
                    annotationCount={p.annotations.length}
                    displayIndex={idx}
                    isActive={idx === safePageIdx}
                    canDelete={edits.pages.length > 1}
                    isFirst={idx === 0}
                    isLast={idx === edits.pages.length - 1}
                    onSelect={handleSelectPage}
                    onRotate={handleRotatePage}
                    onMoveUp={handleMovePageUp}
                    onMoveDown={handleMovePageDown}
                    onDelete={handleDeletePage}
                  />
                ))}
                <button
                  type="button"
                  onClick={handleAddBlankPage}
                  className="w-full py-2 rounded-lg border border-dashed border-slate-300 bg-white hover:border-rose-400 hover:bg-rose-50/50 text-slate-600 hover:text-rose-700 text-xs font-medium flex items-center justify-center gap-1 transition-colors"
                >
                  <Plus className="w-3.5 h-3.5" /> 新增空白页
                </button>
              </div>
            </aside>

            {/* Main PDF Page Stage */}
            <div className="flex-1 overflow-auto p-8 flex justify-center items-start">
              {loadingPdf ? (
                <div className="text-slate-500 text-sm py-20">正在渲染 PDF 页面…</div>
              ) : (
                <div
                  className="relative bg-white shadow-lg border border-slate-300/80 select-none shrink-0"
                  style={{ width: pageSize.width, height: pageSize.height }}
                >
                  <canvas
                    ref={mainCanvasRef}
                    style={{ width: pageSize.width, height: pageSize.height }}
                    className="block pointer-events-none"
                  />

                  {/* SVG Vector Layer for Paths */}
                  <svg
                    className="absolute inset-0 w-full h-full pointer-events-none"
                    viewBox={`0 0 ${pageSize.width} ${pageSize.height}`}
                  >
                    {currentPage?.annotations
                      .filter(
                        (a): a is PdfPathAnnotation => a.type === 'pen' || a.type === 'highlight',
                      )
                      .map((ann) => {
                        const d = ann.points
                          .map(
                            (pt, i) =>
                              `${i === 0 ? 'M' : 'L'} ${pt.x * pageSize.width} ${
                                pt.y * pageSize.height
                              }`,
                          )
                          .join(' ')
                        const isSel = selectedAnnId === ann.id
                        return (
                          <path
                            key={ann.id}
                            d={d}
                            fill="none"
                            stroke={ann.color}
                            strokeWidth={ann.strokeWidth * (pageSize.width / 800)}
                            strokeLinecap="round"
                            strokeLinejoin="round"
                            strokeOpacity={ann.type === 'highlight' ? 0.35 : 1}
                            className={tool === 'select' ? 'pointer-events-auto cursor-pointer' : ''}
                            style={isSel ? { filter: 'drop-shadow(0 0 3px #2563EB)' } : undefined}
                            onClick={(e) => {
                              if (tool !== 'select') return
                              e.stopPropagation()
                              setSelectedAnnId(ann.id)
                            }}
                          />
                        )
                      })}

                    {/* Direct-DOM live freehand stroke (zero React re-renders during draw) */}
                    <path
                      ref={draftPathSvgRef}
                      d=""
                      fill="none"
                      strokeLinecap="round"
                      strokeLinejoin="round"
                      style={{ display: 'none' }}
                    />
                  </svg>

                  {/* Interactive Annotation Layer */}
                  <div
                    ref={overlayRef}
                    onPointerDown={handleOverlayPointerDown}
                    onPointerMove={handleOverlayPointerMove}
                    onPointerUp={handleOverlayPointerUp}
                    className={`absolute inset-0 ${
                      tool === 'select'
                        ? 'cursor-default'
                        : tool === 'text'
                        ? 'cursor-text'
                        : 'cursor-crosshair'
                    }`}
                  >
                    {/* Direct-DOM live box preview */}
                    <div
                      ref={draftBoxDivRef}
                      className="absolute pointer-events-none"
                      style={{ display: 'none' }}
                    />

                    {/* Box-based Annotations */}
                    {currentPage?.annotations.filter(isBoxAnnotation).map((ann) => {
                      const isSel = selectedAnnId === ann.id
                      const bindBoxRef = (el: HTMLDivElement | null) => {
                        if (el) boxElemMapRef.current.set(ann.id, el)
                        else boxElemMapRef.current.delete(ann.id)
                      }
                      const baseStyle: React.CSSProperties = {
                        left: `${ann.x * 100}%`,
                        top: `${ann.y * 100}%`,
                        width: `${ann.width * 100}%`,
                        height: `${ann.height * 100}%`,
                      }

                      const resizeHandle = isSel && (
                        <div
                          onPointerDown={(e) => startBoxInteraction(e, ann, 'resize')}
                          className="absolute -right-1.5 -bottom-1.5 w-3.5 h-3.5 bg-blue-600 border-2 border-white rounded-full cursor-nwse-resize z-20"
                        />
                      )

                      if (ann.type === 'whiteout') {
                        return (
                          <div
                            key={ann.id}
                            ref={bindBoxRef}
                            style={{ ...baseStyle, backgroundColor: ann.fillColor || '#FFFFFF' }}
                            onPointerDown={(e) => {
                              if (tool !== 'select') return
                              startBoxInteraction(e, ann, 'move')
                            }}
                            className={`absolute ${
                              tool === 'select' ? 'cursor-move' : 'pointer-events-none'
                            } ${
                              isSel
                                ? 'ring-2 ring-blue-500 ring-dashed'
                                : 'hover:ring-1 hover:ring-slate-300'
                            }`}
                          >
                            {resizeHandle}
                          </div>
                        )
                      }

                      if (ann.type === 'rect') {
                        return (
                          <div
                            key={ann.id}
                            ref={bindBoxRef}
                            style={{
                              ...baseStyle,
                              border: `${ann.strokeWidth * (pageSize.width / 800)}px solid ${
                                ann.strokeColor
                              }`,
                              backgroundColor: ann.fillColor || 'transparent',
                            }}
                            onPointerDown={(e) => {
                              if (tool !== 'select') return
                              startBoxInteraction(e, ann, 'move')
                            }}
                            className={`absolute ${
                              tool === 'select' ? 'cursor-move' : 'pointer-events-none'
                            } ${isSel ? 'ring-2 ring-blue-500 ring-offset-1' : ''}`}
                          >
                            {resizeHandle}
                          </div>
                        )
                      }

                      if (ann.type === 'image') {
                        return (
                          <div
                            key={ann.id}
                            ref={bindBoxRef}
                            style={baseStyle}
                            onPointerDown={(e) => {
                              if (tool !== 'select') return
                              startBoxInteraction(e, ann, 'move')
                            }}
                            className={`absolute ${
                              tool === 'select' ? 'cursor-move' : 'pointer-events-none'
                            } ${isSel ? 'ring-2 ring-blue-500 ring-dashed' : ''}`}
                          >
                            <img
                              src={ann.dataUrl}
                              alt="签名/印章"
                              draggable={false}
                              className="w-full h-full object-contain pointer-events-none"
                            />
                            {resizeHandle}
                          </div>
                        )
                      }

                      const isEditingThis = editingTextId === ann.id
                      const scaledFontSize = Math.max(9, ann.fontSize * (pageSize.width / 800))

                      return (
                        <div
                          key={ann.id}
                          ref={bindBoxRef}
                          style={{
                            ...baseStyle,
                            backgroundColor: ann.bgColor || 'transparent',
                          }}
                          onPointerDown={(e) => {
                            if (isEditingThis) return
                            if (tool === 'text') {
                              // Clicking an existing text box in 'text' tool edits it directly
                              e.preventDefault()
                              e.stopPropagation()
                              if (flushActiveTextRef.current) flushActiveTextRef.current()
                              setSelectedAnnId(ann.id)
                              setEditingTextId(ann.id)
                              return
                            }
                            if (tool !== 'select') return
                            startBoxInteraction(e, ann, 'move')
                          }}
                          onDoubleClick={(e) => {
                            e.stopPropagation()
                            setSelectedAnnId(ann.id)
                            setEditingTextId(ann.id)
                          }}
                          className={`absolute ${
                            tool === 'select' && !isEditingThis
                              ? 'cursor-move'
                              : tool === 'text'
                              ? 'cursor-text'
                              : isEditingThis
                              ? ''
                              : 'pointer-events-none'
                          } ${
                            isSel || isEditingThis
                              ? 'ring-2 ring-blue-500 rounded-xs bg-white/40 z-10'
                              : 'hover:ring-1 hover:ring-blue-300'
                          }`}
                        >
                          {isEditingThis ? (
                            <InlinePdfTextarea
                              annId={ann.id}
                              initialText={ann.text}
                              fontSize={scaledFontSize}
                              color={ann.color}
                              bold={ann.bold}
                              onRegisterFlush={handleRegisterFlush}
                              onCommit={handleCommitTextAnnotation}
                              onDone={handleDoneEditingText}
                            />
                          ) : (
                            <div
                              style={{
                                fontSize: scaledFontSize,
                                color: ann.color,
                                fontWeight: ann.bold ? 700 : 400,
                                lineHeight: 1.35,
                              }}
                              className="w-full h-full p-1 whitespace-pre-wrap break-words overflow-hidden"
                            >
                              {ann.text}
                            </div>
                          )}
                          {resizeHandle}
                        </div>
                      )
                    })}
                  </div>
                </div>
              )}
            </div>
          </div>

          {/* Status Bar */}
          <div className="bg-white border-t border-slate-200 px-4 py-1.5 text-xs text-slate-500 flex items-center justify-between">
            <div>
              第 {safePageIdx + 1} / {edits.pages.length} 页 · 当前页标注：
              {currentPage?.annotations.length || 0} 项
            </div>
            <div>提示：使用「涂白遮盖」+「文字」可修改原文内容 · 双击文本框可重新编辑</div>
          </div>

          {showSignatureModal && (
            <SignatureModal
              onConfirm={handleInsertSignature}
              onClose={() => setShowSignatureModal(false)}
            />
          )}
        </div>
      )
    },
  ),
)
