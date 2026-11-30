import React, {
  useCallback,
  useEffect,
  useImperativeHandle,
  useMemo,
  useRef,
  useState,
} from 'react'
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  Bold,
  Calculator,
  Columns3,
  Download,
  Eraser,
  Italic,
  PaintBucket,
  Palette,
  Plus,
  Redo2,
  Rows3,
  Search,
  Trash2,
  Underline,
  Undo2,
  X,
} from 'lucide-react'
import type { ExcelCellData, ExcelCellStyle, ExcelSheetData, ExcelWorkbookData } from '../types'
import {
  DEFAULT_COL_WIDTH,
  cellKey,
  colIndexToLetter,
  createEmptySheet,
  evaluateCellDisplayValue,
  exportSheetToCsvBlob,
} from '../utils/excelUtils'
import { downloadBlob, ensureExtension } from '../utils/download'

export interface ExcelEditorHandle {
  getLatestData: () => ExcelWorkbookData
}

interface ExcelEditorProps {
  docId: string
  docName: string
  initialData: ExcelWorkbookData
  onDirtyChange: (next: ExcelWorkbookData) => void
  onMarkDirty: () => void
}

const FONT_COLORS = ['#0F172A', '#DC2626', '#EA580C', '#16A34A', '#2563EB', '#7C3AED', '#64748B']
const FILL_COLORS = ['transparent', '#FEF3C7', '#DBEAFE', '#DCFCE7', '#FEE2E2', '#F1F5F9', '#E9D5FF']
const ROW_HEIGHT = 32
const OVERSCAN = 10

interface ExcelRowProps {
  rowIndex: number
  cols: number
  cells: Record<string, ExcelCellData>
  displayMap: Record<string, string>
  selectedCol: number | null
  editingCol: number | null
  draftValue: string
  searchLower: string
  cellInputRef: React.RefObject<HTMLInputElement>
  onSelectCell: (row: number, col: number) => void
  onStartEditCell: (row: number, col: number) => void
  onDraftChange: (val: string) => void
  onCommitAndMove: (row: number, col: number, nextRow: number, nextCol: number) => void
  onCommitBlur: (row: number, col: number) => void
  onCancelEdit: () => void
}

const ExcelRow: React.FC<ExcelRowProps> = React.memo(
  ({
    rowIndex,
    cols,
    cells,
    displayMap,
    selectedCol,
    editingCol,
    draftValue,
    searchLower,
    cellInputRef,
    onSelectCell,
    onStartEditCell,
    onDraftChange,
    onCommitAndMove,
    onCommitBlur,
    onCancelEdit,
  }) => {
    const isSelectedRow = selectedCol !== null
    return (
      <tr style={{ height: ROW_HEIGHT }}>
        <td
          className={`w-12 text-center text-xs font-medium border-b border-r border-slate-300 sticky left-0 z-[5] ${
            isSelectedRow ? 'bg-emerald-100 text-emerald-800' : 'bg-slate-100 text-slate-500'
          }`}
        >
          {rowIndex + 1}
        </td>
        {Array.from({ length: cols }, (_, c) => {
          const k = cellKey(rowIndex, c)
          const cell = cells[k]
          const display = displayMap[k] ?? ''
          const isSelected = selectedCol === c
          const isEditing = editingCol === c
          const isMatch = !!searchLower && display.toLowerCase().includes(searchLower)
          const st = cell?.style

          return (
            <td
              key={c}
              onClick={() => onSelectCell(rowIndex, c)}
              onDoubleClick={() => onStartEditCell(rowIndex, c)}
              style={{
                backgroundColor: isMatch ? '#FEF08A' : st?.bgColor || '#FFFFFF',
                color: st?.color || '#0F172A',
                fontWeight: st?.bold ? 700 : 400,
                fontStyle: st?.italic ? 'italic' : 'normal',
                textDecoration: st?.underline ? 'underline' : 'none',
                textAlign: st?.align || 'left',
              }}
              className={`border-b border-r border-slate-200 px-2 text-sm relative truncate cursor-cell ${
                isSelected ? 'ring-2 ring-inset ring-emerald-600 z-[2]' : 'hover:bg-slate-50/70'
              }`}
            >
              {isEditing ? (
                <input
                  ref={cellInputRef}
                  type="text"
                  value={draftValue}
                  onChange={(e) => onDraftChange(e.target.value)}
                  onBlur={() => onCommitBlur(rowIndex, c)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      e.preventDefault()
                      onCommitAndMove(rowIndex, c, rowIndex + 1, c)
                    } else if (e.key === 'Tab') {
                      e.preventDefault()
                      onCommitAndMove(rowIndex, c, rowIndex, c + 1)
                    } else if (e.key === 'Escape') {
                      e.preventDefault()
                      onCancelEdit()
                    }
                  }}
                  className="w-full h-full bg-white text-slate-900 outline-none text-sm"
                />
              ) : (
                <span className="block truncate">{display}</span>
              )}
            </td>
          )
        })}
      </tr>
    )
  },
)

export const ExcelEditor = React.memo(
  React.forwardRef<ExcelEditorHandle, ExcelEditorProps>(
    ({ docId, docName, initialData, onDirtyChange, onMarkDirty }, ref) => {
      const [data, setData] = useState<ExcelWorkbookData>(initialData)
      const [selected, setSelected] = useState<{ row: number; col: number }>({ row: 0, col: 0 })
      const [editing, setEditing] = useState(false)
      const [draftValue, setDraftValue] = useState('')
      const [searchQuery, setSearchQuery] = useState('')
      const [showColorPicker, setShowColorPicker] = useState<'font' | 'fill' | null>(null)
      const [showFormulaHelper, setShowFormulaHelper] = useState(false)
      const [renamingSheetIdx, setRenamingSheetIdx] = useState<number | null>(null)
      const [sheetNameDraft, setSheetNameDraft] = useState('')
      const [undoStack, setUndoStack] = useState<ExcelWorkbookData[]>([])
      const [redoStack, setRedoStack] = useState<ExcelWorkbookData[]>([])
      const [resizingPreview, setResizingPreview] = useState<{ col: number; width: number } | null>(
        null,
      )

      // Virtual scrolling viewport metrics
      const [scrollTop, setScrollTop] = useState(0)
      const [viewportHeight, setViewportHeight] = useState(640)

      const gridContainerRef = useRef<HTMLDivElement>(null)
      const cellInputRef = useRef<HTMLInputElement>(null)
      const resizingRef = useRef<{
        col: number
        startX: number
        startWidth: number
        latestWidth: number
      } | null>(null)

      const dataRef = useRef(data)
      dataRef.current = data
      const draftValueRef = useRef(draftValue)
      draftValueRef.current = draftValue
      const selectedRef = useRef(selected)
      selectedRef.current = selected
      const editingRef = useRef(editing)
      editingRef.current = editing

      const syncTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
      const dirtyNotifiedRef = useRef(false)
      const onDirtyChangeRef = useRef(onDirtyChange)
      const onMarkDirtyRef = useRef(onMarkDirty)
      onDirtyChangeRef.current = onDirtyChange
      onMarkDirtyRef.current = onMarkDirty

      // Reset local workbook when opening a different document
      useEffect(() => {
        setData(initialData)
        setSelected({ row: 0, col: 0 })
        setEditing(false)
        setUndoStack([])
        setRedoStack([])
        dirtyNotifiedRef.current = false
        return () => {
          if (syncTimerRef.current) clearTimeout(syncTimerRef.current)
        }
      }, [docId])

      // Measure grid viewport height for virtualization
      useEffect(() => {
        const el = gridContainerRef.current
        if (!el) return
        const updateHeight = () => setViewportHeight(el.clientHeight || 640)
        updateHeight()
        const ro = new ResizeObserver(updateHeight)
        ro.observe(el)
        return () => ro.disconnect()
      }, [])

      const scheduleParentSync = useCallback((next: ExcelWorkbookData) => {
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

      const activeSheetIndex = Math.min(
        data.activeSheetIndex,
        Math.max(0, data.sheets.length - 1),
      )
      const sheet: ExcelSheetData = data.sheets[activeSheetIndex] || createEmptySheet()
      const activeKey = cellKey(selected.row, selected.col)
      const activeCell = sheet.cells[activeKey]
      const activeCellLabel = `${colIndexToLetter(selected.col)}${selected.row + 1}`

      useEffect(() => {
        setDraftValue(activeCell?.value ?? '')
        setEditing(false)
      }, [activeKey, activeSheetIndex, activeCell?.value])

      const applyChange = useCallback(
        (updater: (prev: ExcelWorkbookData) => ExcelWorkbookData, recordHistory = true) => {
          const prev = dataRef.current
          const next = updater(prev)
          if (next === prev) return
          if (recordHistory) {
            setUndoStack((u) => [...u.slice(-29), prev])
            setRedoStack([])
          }
          dataRef.current = next
          setData(next)
          scheduleParentSync(next)
        },
        [scheduleParentSync],
      )

      const commitCellValue = useCallback(
        (row: number, col: number, value: string): ExcelWorkbookData => {
          const prev = dataRef.current
          const sIdx = Math.min(prev.activeSheetIndex, Math.max(0, prev.sheets.length - 1))
          const curSheet = prev.sheets[sIdx]
          if (!curSheet) return prev

          const k = cellKey(row, col)
          const existing = curSheet.cells[k]
          if ((existing?.value ?? '') === value) return prev

          const nextCells = { ...curSheet.cells }
          if (value === '' && !existing?.style) {
            delete nextCells[k]
          } else {
            nextCells[k] = { ...existing, value }
          }

          const next: ExcelWorkbookData = {
            ...prev,
            sheets: prev.sheets.map((s, idx) =>
              idx === sIdx ? { ...s, cells: nextCells } : s,
            ),
          }
          setUndoStack((u) => [...u.slice(-29), prev])
          setRedoStack([])
          dataRef.current = next
          setData(next)
          scheduleParentSync(next)
          return next
        },
        [scheduleParentSync],
      )

      // Imperative flush for Save / Export / Back
      useImperativeHandle(
        ref,
        () => ({
          getLatestData: () => {
            if (syncTimerRef.current) {
              clearTimeout(syncTimerRef.current)
              syncTimerRef.current = null
            }
            dirtyNotifiedRef.current = false
            const cur = selectedRef.current
            const latest = commitCellValue(cur.row, cur.col, draftValueRef.current)
            return latest
          },
        }),
        [commitCellValue],
      )

      const handleUndo = useCallback(() => {
        if (undoStack.length === 0) return
        const previous = undoStack[undoStack.length - 1]
        setUndoStack((s) => s.slice(0, -1))
        setRedoStack((s) => [...s, dataRef.current])
        dataRef.current = previous
        setData(previous)
        scheduleParentSync(previous)
      }, [undoStack, scheduleParentSync])

      const handleRedo = useCallback(() => {
        if (redoStack.length === 0) return
        const next = redoStack[redoStack.length - 1]
        setRedoStack((s) => s.slice(0, -1))
        setUndoStack((s) => [...s, dataRef.current])
        dataRef.current = next
        setData(next)
        scheduleParentSync(next)
      }, [redoStack, scheduleParentSync])

      const updateCurrentSheet = useCallback(
        (updater: (s: ExcelSheetData) => ExcelSheetData, recordHistory = true) => {
          applyChange((prev) => {
            const sIdx = Math.min(prev.activeSheetIndex, Math.max(0, prev.sheets.length - 1))
            return {
              ...prev,
              sheets: prev.sheets.map((s, idx) => (idx === sIdx ? updater(s) : s)),
            }
          }, recordHistory)
        },
        [applyChange],
      )

      const toggleCellStyle = (patch: Partial<ExcelCellStyle>) => {
        updateCurrentSheet((s) => {
          const existing = s.cells[activeKey] || { value: '' }
          const nextStyle: ExcelCellStyle = { ...existing.style, ...patch }
          if (patch.bgColor === 'transparent') delete nextStyle.bgColor
          return {
            ...s,
            cells: {
              ...s.cells,
              [activeKey]: { ...existing, style: nextStyle },
            },
          }
        })
      }

      const insertRowBelow = () => {
        const insertAt = selected.row + 1
        updateCurrentSheet((s) => {
          const nextCells: typeof s.cells = {}
          for (const [k, v] of Object.entries(s.cells)) {
            const [r, c] = k.split(':').map(Number)
            const newR = r >= insertAt ? r + 1 : r
            nextCells[cellKey(newR, c)] = v
          }
          return { ...s, rows: s.rows + 1, cells: nextCells }
        })
      }

      const deleteCurrentRow = () => {
        if (sheet.rows <= 1) return
        const targetRow = selected.row
        updateCurrentSheet((s) => {
          const nextCells: typeof s.cells = {}
          for (const [k, v] of Object.entries(s.cells)) {
            const [r, c] = k.split(':').map(Number)
            if (r === targetRow) continue
            const newR = r > targetRow ? r - 1 : r
            nextCells[cellKey(newR, c)] = v
          }
          return { ...s, rows: Math.max(10, s.rows - 1), cells: nextCells }
        })
      }

      const insertColRight = () => {
        const insertAt = selected.col + 1
        updateCurrentSheet((s) => {
          const nextCells: typeof s.cells = {}
          for (const [k, v] of Object.entries(s.cells)) {
            const [r, c] = k.split(':').map(Number)
            const newC = c >= insertAt ? c + 1 : c
            nextCells[cellKey(r, newC)] = v
          }
          const nextWidths: Record<number, number> = {}
          for (const [cStr, w] of Object.entries(s.colWidths)) {
            const c = Number(cStr)
            nextWidths[c >= insertAt ? c + 1 : c] = w
          }
          return { ...s, cols: s.cols + 1, cells: nextCells, colWidths: nextWidths }
        })
      }

      const deleteCurrentCol = () => {
        if (sheet.cols <= 1) return
        const targetCol = selected.col
        updateCurrentSheet((s) => {
          const nextCells: typeof s.cells = {}
          for (const [k, v] of Object.entries(s.cells)) {
            const [r, c] = k.split(':').map(Number)
            if (c === targetCol) continue
            const newC = c > targetCol ? c - 1 : c
            nextCells[cellKey(r, newC)] = v
          }
          return { ...s, cols: Math.max(6, s.cols - 1), cells: nextCells }
        })
      }

      const clearCurrentCell = () => {
        updateCurrentSheet((s) => {
          const nextCells = { ...s.cells }
          delete nextCells[activeKey]
          return { ...s, cells: nextCells }
        })
        setDraftValue('')
      }

      const addSheet = () => {
        const newName = `Sheet${data.sheets.length + 1}`
        applyChange((prev) => ({
          activeSheetIndex: prev.sheets.length,
          sheets: [...prev.sheets, createEmptySheet(newName)],
        }))
        setSelected({ row: 0, col: 0 })
      }

      const deleteSheet = (idx: number) => {
        if (data.sheets.length <= 1) return
        applyChange((prev) => {
          const nextSheets = prev.sheets.filter((_, i) => i !== idx)
          return {
            activeSheetIndex: Math.min(prev.activeSheetIndex, nextSheets.length - 1),
            sheets: nextSheets,
          }
        })
      }

      const renameSheet = (idx: number, name: string) => {
        const trimmed = name.trim()
        if (!trimmed) return
        applyChange((prev) => ({
          ...prev,
          sheets: prev.sheets.map((s, i) => (i === idx ? { ...s, name: trimmed } : s)),
        }))
      }

      // Smooth RAF-throttled column resizing (commits once on mouseup)
      useEffect(() => {
        let rafId: number | null = null
        const onMove = (e: MouseEvent) => {
          const r = resizingRef.current
          if (!r) return
          const nextWidth = Math.max(54, Math.min(420, r.startWidth + (e.clientX - r.startX)))
          r.latestWidth = nextWidth
          if (rafId !== null) return
          rafId = requestAnimationFrame(() => {
            rafId = null
            if (resizingRef.current) {
              setResizingPreview({
                col: resizingRef.current.col,
                width: resizingRef.current.latestWidth,
              })
            }
          })
        }
        const onUp = () => {
          const r = resizingRef.current
          if (!r) return
          resizingRef.current = null
          if (rafId !== null) {
            cancelAnimationFrame(rafId)
            rafId = null
          }
          setResizingPreview(null)
          updateCurrentSheet(
            (s) => ({
              ...s,
              colWidths: { ...s.colWidths, [r.col]: r.latestWidth },
            }),
            false,
          )
        }
        window.addEventListener('mousemove', onMove)
        window.addEventListener('mouseup', onUp)
        return () => {
          window.removeEventListener('mousemove', onMove)
          window.removeEventListener('mouseup', onUp)
          if (rafId !== null) cancelAnimationFrame(rafId)
        }
      }, [updateCurrentSheet])

      // Stable row callbacks so React.memo works effectively
      const handleSelectCell = useCallback(
        (row: number, col: number) => {
          const cur = selectedRef.current
          if (cur.row !== row || cur.col !== col) {
            if (editingRef.current) {
              commitCellValue(cur.row, cur.col, draftValueRef.current)
              setEditing(false)
            }
            setSelected({ row, col })
          }
        },
        [commitCellValue],
      )

      const handleStartEditCell = useCallback((row: number, col: number) => {
        const curSheet =
          dataRef.current.sheets[
            Math.min(dataRef.current.activeSheetIndex, Math.max(0, dataRef.current.sheets.length - 1))
          ]
        const raw = curSheet?.cells[cellKey(row, col)]?.value ?? ''
        setSelected({ row, col })
        setDraftValue(raw)
        setEditing(true)
        setTimeout(() => cellInputRef.current?.focus(), 0)
      }, [])

      const handleCommitBlur = useCallback(
        (row: number, col: number) => {
          commitCellValue(row, col, draftValueRef.current)
          setEditing(false)
        },
        [commitCellValue],
      )

      const handleCommitAndMove = useCallback(
        (row: number, col: number, nextRow: number, nextCol: number) => {
          commitCellValue(row, col, draftValueRef.current)
          setEditing(false)
          const curSheet =
            dataRef.current.sheets[
              Math.min(
                dataRef.current.activeSheetIndex,
                Math.max(0, dataRef.current.sheets.length - 1),
              )
            ]
          setSelected({
            row: Math.min((curSheet?.rows ?? 40) - 1, Math.max(0, nextRow)),
            col: Math.min((curSheet?.cols ?? 16) - 1, Math.max(0, nextCol)),
          })
        },
        [commitCellValue],
      )

      const handleCancelEdit = useCallback(() => {
        const cur = selectedRef.current
        const curSheet =
          dataRef.current.sheets[
            Math.min(dataRef.current.activeSheetIndex, Math.max(0, dataRef.current.sheets.length - 1))
          ]
        setDraftValue(curSheet?.cells[cellKey(cur.row, cur.col)]?.value ?? '')
        setEditing(false)
      }, [])

      const handleGridScroll = useCallback((e: React.UIEvent<HTMLDivElement>) => {
        const top = e.currentTarget.scrollTop
        setScrollTop(top)
      }, [])

      const handleGridKeyDown = (e: React.KeyboardEvent) => {
        if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'z') {
          e.preventDefault()
          if (e.shiftKey) handleRedo()
          else handleUndo()
          return
        }
        if (editing) return

        if (e.key === 'ArrowUp') {
          e.preventDefault()
          setSelected((s) => ({ ...s, row: Math.max(0, s.row - 1) }))
        } else if (e.key === 'ArrowDown') {
          e.preventDefault()
          setSelected((s) => ({ ...s, row: Math.min(sheet.rows - 1, s.row + 1) }))
        } else if (e.key === 'ArrowLeft') {
          e.preventDefault()
          setSelected((s) => ({ ...s, col: Math.max(0, s.col - 1) }))
        } else if (e.key === 'ArrowRight' || e.key === 'Tab') {
          e.preventDefault()
          setSelected((s) => ({ ...s, col: Math.min(sheet.cols - 1, s.col + 1) }))
        } else if (e.key === 'Enter' || e.key === 'F2') {
          e.preventDefault()
          setEditing(true)
          setTimeout(() => cellInputRef.current?.focus(), 0)
        } else if (e.key === 'Delete' || e.key === 'Backspace') {
          e.preventDefault()
          commitCellValue(selected.row, selected.col, '')
          setDraftValue('')
        } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
          setDraftValue(e.key)
          setEditing(true)
          setTimeout(() => cellInputRef.current?.focus(), 0)
        }
      }

      // Memoized formula evaluation (only recomputes when sheet.cells changes, never on navigation)
      const displayMap = useMemo(() => {
        const out: Record<string, string> = {}
        for (const k of Object.keys(sheet.cells)) {
          const [r, c] = k.split(':').map(Number)
          out[k] = evaluateCellDisplayValue(r, c, sheet.cells)
        }
        return out
      }, [sheet.cells])

      const searchLower = searchQuery.trim().toLowerCase()
      const matchCount = useMemo(() => {
        if (!searchLower) return 0
        return Object.values(displayMap).filter((v) => v.toLowerCase().includes(searchLower)).length
      }, [displayMap, searchLower])

      // Compute visible row range for virtualization
      const startRow = Math.max(0, Math.floor(scrollTop / ROW_HEIGHT) - OVERSCAN)
      const endRow = Math.min(
        sheet.rows - 1,
        Math.ceil((scrollTop + viewportHeight) / ROW_HEIGHT) + OVERSCAN,
      )
      const topSpacerHeight = startRow * ROW_HEIGHT
      const bottomSpacerHeight = Math.max(0, (sheet.rows - 1 - endRow) * ROW_HEIGHT)

      const visibleRowIndices: number[] = []
      for (let r = startRow; r <= endRow; r++) {
        visibleRowIndices.push(r)
      }

      const btnCls = (active = false) =>
        `p-1.5 rounded-md transition-colors text-xs flex items-center justify-center gap-1 ${
          active
            ? 'bg-emerald-100 text-emerald-700'
            : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
        }`

      return (
        <div
          className="flex-1 flex flex-col min-h-0 bg-white select-none"
          onClick={() => {
            setShowColorPicker(null)
            setShowFormulaHelper(false)
          }}
        >
          {/* Spreadsheet Toolbar */}
          <div className="bg-white border-b border-slate-200 px-4 py-2 flex flex-wrap items-center gap-1 z-20">
            <button
              type="button"
              onClick={handleUndo}
              disabled={undoStack.length === 0}
              className={`${btnCls()} disabled:opacity-35`}
              title="撤销 (Ctrl+Z)"
            >
              <Undo2 className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={handleRedo}
              disabled={redoStack.length === 0}
              className={`${btnCls()} disabled:opacity-35`}
              title="重做 (Ctrl+Shift+Z)"
            >
              <Redo2 className="w-4 h-4" />
            </button>

            <div className="w-px h-5 bg-slate-200 mx-1" />

            <button
              type="button"
              onClick={() => toggleCellStyle({ bold: !activeCell?.style?.bold })}
              className={btnCls(!!activeCell?.style?.bold)}
              title="加粗"
            >
              <Bold className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() => toggleCellStyle({ italic: !activeCell?.style?.italic })}
              className={btnCls(!!activeCell?.style?.italic)}
              title="斜体"
            >
              <Italic className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() => toggleCellStyle({ underline: !activeCell?.style?.underline })}
              className={btnCls(!!activeCell?.style?.underline)}
              title="下划线"
            >
              <Underline className="w-4 h-4" />
            </button>

            <div className="relative" onClick={(e) => e.stopPropagation()}>
              <button
                type="button"
                onClick={() => setShowColorPicker((v) => (v === 'font' ? null : 'font'))}
                className={btnCls()}
                title="文字颜色"
              >
                <Palette className="w-4 h-4" />
              </button>
              {showColorPicker === 'font' && (
                <div className="absolute left-0 top-9 bg-white border border-slate-200 rounded-lg shadow-lg p-2 flex items-center gap-1.5 z-30">
                  {FONT_COLORS.map((c) => (
                    <button
                      key={c}
                      type="button"
                      onClick={() => {
                        toggleCellStyle({ color: c })
                        setShowColorPicker(null)
                      }}
                      className="w-5 h-5 rounded-full border border-slate-300 hover:scale-110 transition-transform"
                      style={{ backgroundColor: c }}
                    />
                  ))}
                </div>
              )}
            </div>

            <div className="relative" onClick={(e) => e.stopPropagation()}>
              <button
                type="button"
                onClick={() => setShowColorPicker((v) => (v === 'fill' ? null : 'fill'))}
                className={btnCls()}
                title="单元格背景色"
              >
                <PaintBucket className="w-4 h-4" />
              </button>
              {showColorPicker === 'fill' && (
                <div className="absolute left-0 top-9 bg-white border border-slate-200 rounded-lg shadow-lg p-2 flex items-center gap-1.5 z-30">
                  {FILL_COLORS.map((c) => (
                    <button
                      key={c}
                      type="button"
                      onClick={() => {
                        toggleCellStyle({ bgColor: c })
                        setShowColorPicker(null)
                      }}
                      className="w-5 h-5 rounded-full border border-slate-300 hover:scale-110 transition-transform text-[10px] flex items-center justify-center"
                      style={{ backgroundColor: c === 'transparent' ? '#fff' : c }}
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
              onClick={() => toggleCellStyle({ align: 'left' })}
              className={btnCls(activeCell?.style?.align === 'left')}
              title="左对齐"
            >
              <AlignLeft className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() => toggleCellStyle({ align: 'center' })}
              className={btnCls(activeCell?.style?.align === 'center')}
              title="居中对齐"
            >
              <AlignCenter className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={() => toggleCellStyle({ align: 'right' })}
              className={btnCls(activeCell?.style?.align === 'right')}
              title="右对齐"
            >
              <AlignRight className="w-4 h-4" />
            </button>

            <div className="w-px h-5 bg-slate-200 mx-1" />

            <button
              type="button"
              onClick={insertRowBelow}
              className={btnCls()}
              title="在当前行下方插入行"
            >
              <Rows3 className="w-3.5 h-3.5" /> +行
            </button>
            <button type="button" onClick={deleteCurrentRow} className={btnCls()} title="删除当前行">
              删行
            </button>
            <button
              type="button"
              onClick={insertColRight}
              className={btnCls()}
              title="在当前列右侧插入列"
            >
              <Columns3 className="w-3.5 h-3.5" /> +列
            </button>
            <button type="button" onClick={deleteCurrentCol} className={btnCls()} title="删除当前列">
              删列
            </button>
            <button type="button" onClick={clearCurrentCell} className={btnCls()} title="清除当前单元格">
              <Eraser className="w-3.5 h-3.5" />
            </button>

            <div className="w-px h-5 bg-slate-200 mx-1" />

            <div className="relative" onClick={(e) => e.stopPropagation()}>
              <button
                type="button"
                onClick={() => setShowFormulaHelper((v) => !v)}
                className={btnCls(showFormulaHelper)}
                title="插入常用公式"
              >
                <Calculator className="w-3.5 h-3.5" /> 公式
              </button>
              {showFormulaHelper && (
                <div className="absolute left-0 top-9 bg-white border border-slate-200 rounded-lg shadow-lg p-1.5 w-44 z-30 text-xs">
                  {[
                    { label: '求和 SUM', tpl: '=SUM(A1:A10)' },
                    { label: '平均值 AVERAGE', tpl: '=AVERAGE(A1:A10)' },
                    { label: '计数 COUNT', tpl: '=COUNT(A1:A10)' },
                    { label: '最大值 MAX', tpl: '=MAX(A1:A10)' },
                    { label: '最小值 MIN', tpl: '=MIN(A1:A10)' },
                  ].map((item) => (
                    <button
                      key={item.label}
                      type="button"
                      onClick={() => {
                        setDraftValue(item.tpl)
                        setEditing(true)
                        setShowFormulaHelper(false)
                        setTimeout(() => cellInputRef.current?.focus(), 0)
                      }}
                      className="w-full text-left px-2.5 py-1.5 rounded hover:bg-emerald-50 hover:text-emerald-700 flex justify-between"
                    >
                      <span>{item.label}</span>
                    </button>
                  ))}
                </div>
              )}
            </div>

            <div className="ml-auto flex items-center gap-2">
              <div className="relative flex items-center">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="查找单元格…"
                  className="pl-7 pr-7 py-1 text-xs border border-slate-200 rounded-md w-40 focus:outline-none focus:border-emerald-500"
                />
                {searchQuery && (
                  <button
                    type="button"
                    onClick={() => setSearchQuery('')}
                    className="absolute right-2 text-slate-400 hover:text-slate-600"
                  >
                    <X className="w-3 h-3" />
                  </button>
                )}
              </div>
              {searchQuery && (
                <span className="text-xs text-emerald-600 font-medium">{matchCount} 处匹配</span>
              )}
              <button
                type="button"
                onClick={() =>
                  downloadBlob(exportSheetToCsvBlob(sheet), ensureExtension(docName, '.csv'))
                }
                className="text-xs px-2.5 py-1.5 rounded-md border border-slate-200 text-slate-600 hover:bg-slate-50 flex items-center gap-1"
                title="导出当前工作表为 CSV"
              >
                <Download className="w-3.5 h-3.5" />
                CSV
              </button>
            </div>
          </div>

          {/* Formula Bar (deferred commit on Enter / Blur for zero typing lag) */}
          <div className="bg-slate-50 border-b border-slate-200 px-3 py-1.5 flex items-center gap-2">
            <div className="w-16 text-center text-xs font-semibold text-slate-700 bg-white border border-slate-200 rounded py-1">
              {activeCellLabel}
            </div>
            <span className="text-xs font-serif italic font-semibold text-slate-400 px-1">fx</span>
            <input
              type="text"
              value={draftValue}
              onChange={(e) => setDraftValue(e.target.value)}
              onBlur={() => commitCellValue(selected.row, selected.col, draftValue)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  e.preventDefault()
                  commitCellValue(selected.row, selected.col, draftValue)
                  setSelected((s) => ({ ...s, row: Math.min(sheet.rows - 1, s.row + 1) }))
                } else if (e.key === 'Escape') {
                  setDraftValue(activeCell?.value ?? '')
                }
              }}
              placeholder="输入内容或公式（例如 =SUM(B2:B5)、=B2*C2）"
              className="flex-1 bg-white border border-slate-200 rounded px-2.5 py-1 text-sm text-slate-800 focus:outline-none focus:border-emerald-500 font-mono"
            />
          </div>

          {/* Virtualized Grid Container */}
          <div
            ref={gridContainerRef}
            onScroll={handleGridScroll}
            className="flex-1 overflow-auto relative focus:outline-none"
            tabIndex={0}
            onKeyDown={handleGridKeyDown}
          >
            <table className="border-collapse table-fixed">
              <thead className="sticky top-0 z-10">
                <tr>
                  <th className="w-12 min-w-[48px] h-7 bg-slate-100 border-b border-r border-slate-300 sticky left-0 z-20" />
                  {Array.from({ length: sheet.cols }, (_, c) => {
                    const width =
                      resizingPreview && resizingPreview.col === c
                        ? resizingPreview.width
                        : sheet.colWidths[c] || DEFAULT_COL_WIDTH
                    const isSelectedCol = selected.col === c
                    return (
                      <th
                        key={c}
                        style={{ width, minWidth: width }}
                        className={`h-7 text-xs font-medium border-b border-r border-slate-300 relative select-none ${
                          isSelectedCol
                            ? 'bg-emerald-100 text-emerald-800'
                            : 'bg-slate-100 text-slate-600'
                        }`}
                      >
                        {colIndexToLetter(c)}
                        <div
                          onMouseDown={(e) => {
                            e.stopPropagation()
                            resizingRef.current = {
                              col: c,
                              startX: e.clientX,
                              startWidth: width,
                              latestWidth: width,
                            }
                          }}
                          className="absolute right-0 top-0 bottom-0 w-1.5 cursor-col-resize hover:bg-emerald-500/60"
                        />
                      </th>
                    )
                  })}
                </tr>
              </thead>
              <tbody>
                {topSpacerHeight > 0 && (
                  <tr aria-hidden="true" style={{ height: topSpacerHeight }}>
                    <td colSpan={sheet.cols + 1} className="p-0 border-0" />
                  </tr>
                )}

                {visibleRowIndices.map((r) => (
                  <ExcelRow
                    key={r}
                    rowIndex={r}
                    cols={sheet.cols}
                    cells={sheet.cells}
                    displayMap={displayMap}
                    selectedCol={selected.row === r ? selected.col : null}
                    editingCol={editing && selected.row === r ? selected.col : null}
                    draftValue={editing && selected.row === r ? draftValue : ''}
                    searchLower={searchLower}
                    cellInputRef={cellInputRef}
                    onSelectCell={handleSelectCell}
                    onStartEditCell={handleStartEditCell}
                    onDraftChange={setDraftValue}
                    onCommitAndMove={handleCommitAndMove}
                    onCommitBlur={handleCommitBlur}
                    onCancelEdit={handleCancelEdit}
                  />
                ))}

                {bottomSpacerHeight > 0 && (
                  <tr aria-hidden="true" style={{ height: bottomSpacerHeight }}>
                    <td colSpan={sheet.cols + 1} className="p-0 border-0" />
                  </tr>
                )}
              </tbody>
            </table>
          </div>

          {/* Sheet Tabs Bar */}
          <div className="bg-slate-100 border-t border-slate-200 px-3 py-1.5 flex items-center gap-1.5 overflow-x-auto">
            {data.sheets.map((s, idx) => {
              const active = idx === activeSheetIndex
              return (
                <div
                  key={s.id}
                  onClick={() => {
                    if (active) return
                    commitCellValue(selected.row, selected.col, draftValue)
                    applyChange((prev) => ({ ...prev, activeSheetIndex: idx }), false)
                    setSelected({ row: 0, col: 0 })
                  }}
                  onDoubleClick={() => {
                    setRenamingSheetIdx(idx)
                    setSheetNameDraft(s.name)
                  }}
                  className={`group flex items-center gap-1.5 px-3 py-1 rounded-md text-xs font-medium cursor-pointer border transition-colors ${
                    active
                      ? 'bg-white text-emerald-700 border-emerald-300 shadow-xs'
                      : 'bg-slate-200/70 text-slate-600 border-transparent hover:bg-white/70'
                  }`}
                >
                  {renamingSheetIdx === idx ? (
                    <input
                      autoFocus
                      value={sheetNameDraft}
                      onChange={(e) => setSheetNameDraft(e.target.value)}
                      onBlur={() => {
                        renameSheet(idx, sheetNameDraft)
                        setRenamingSheetIdx(null)
                      }}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          renameSheet(idx, sheetNameDraft)
                          setRenamingSheetIdx(null)
                        } else if (e.key === 'Escape') {
                          setRenamingSheetIdx(null)
                        }
                      }}
                      className="w-24 bg-white border border-emerald-400 rounded px-1 outline-none text-slate-800"
                    />
                  ) : (
                    <span>{s.name}</span>
                  )}
                  {data.sheets.length > 1 && (
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation()
                        deleteSheet(idx)
                      }}
                      className="opacity-0 group-hover:opacity-100 text-slate-400 hover:text-red-500 transition-opacity"
                      title="删除工作表"
                    >
                      <Trash2 className="w-3 h-3" />
                    </button>
                  )}
                </div>
              )
            })}

            <button
              type="button"
              onClick={addSheet}
              className="p-1.5 rounded-md text-slate-600 hover:bg-white hover:text-emerald-700 transition-colors"
              title="新建工作表"
            >
              <Plus className="w-4 h-4" />
            </button>

            <div className="ml-auto text-xs text-slate-500 whitespace-nowrap pl-4">
              {sheet.rows} 行 × {sheet.cols} 列 · 双击工作表名可重命名 · 支持 =SUM / =AVERAGE / =COUNT
            </div>
          </div>
        </div>
      )
    },
  ),
)
