import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import {
  ArrowLeft,
  CheckCircle2,
  Clock,
  Download,
  FileSpreadsheet,
  FileText,
  FileType2,
  FolderOpen,
  Loader2,
  Plus,
  Save,
  Search,
  ShieldCheck,
  Sparkles,
  Trash2,
  Upload,
} from 'lucide-react'
import type { IWorkbookData } from '@univerjs/presets'
import type {
  DocType,
  DocumentSummary,
  ExportPermissions,
  PdfEditsData,
  StoredDocument,
} from './types'
import {
  deleteDocument,
  generateId,
  getDocument,
  listDocuments,
  saveDocument,
  saveDocumentDraft,
} from './storage/db'
import { exportHtmlToDocxBlob, parseDocxToHtml } from './utils/wordUtils'
import {
  createEmptyUniverWorkbook,
  exportUniverToCsvBlob,
  exportUniverToXlsxBlob,
  legacyExcelToUniver,
  parseExcelFileToUniver,
} from './utils/excelUtils'
import { exportEditedPdfBlob, initPdfEdits } from './utils/pdfUtils'
import {
  createBlankExcelDocument,
  createBlankPdfDocument,
  createBlankWordDocument,
  createSampleExcelDocument,
  createSamplePdfDocument,
  createSampleWordDocument,
} from './utils/sampleGenerator'
import {
  downloadBlob,
  ensureExtension,
  formatFileSize,
  formatTimeShort,
  formatTimestamp,
} from './utils/download'
import { WordEditor, type WordEditorHandle } from './components/WordEditor'
import { ExcelEditor, type ExcelEditorHandle } from './components/ExcelEditor'
import { PdfEditor, type PdfEditorHandle } from './components/PdfEditor'
import { ExportPermissionModal } from './components/ExportPermissionModal'

interface ToastMessage {
  id: number
  text: string
  kind: 'success' | 'error' | 'info'
}

function detectDocType(filename: string): DocType | 'legacy-doc' | null {
  const lower = filename.toLowerCase()
  if (lower.endsWith('.pdf')) return 'pdf'
  if (lower.endsWith('.docx')) return 'word'
  if (lower.endsWith('.doc')) return 'legacy-doc'
  if (lower.endsWith('.xlsx') || lower.endsWith('.xls') || lower.endsWith('.csv')) return 'excel'
  return null
}

function DocTypeBadge({ type }: { type: DocType }) {
  if (type === 'pdf') {
    return (
      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-[11px] font-semibold bg-rose-100 text-rose-700">
        <FileType2 className="w-3 h-3" /> PDF
      </span>
    )
  }
  if (type === 'word') {
    return (
      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-[11px] font-semibold bg-blue-100 text-blue-700">
        <FileText className="w-3 h-3" /> WORD
      </span>
    )
  }
  return (
    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-[11px] font-semibold bg-emerald-100 text-emerald-700">
      <FileSpreadsheet className="w-3 h-3" /> EXCEL
    </span>
  )
}

export default function App() {
  const [docs, setDocs] = useState<DocumentSummary[]>([])
  const [activeDoc, setActiveDoc] = useState<StoredDocument | null>(null)
  const [docName, setDocName] = useState('')
  const [isDirty, setIsDirty] = useState(false)
  const [saving, setSaving] = useState(false)
  const [lastSavedAt, setLastSavedAt] = useState<number | null>(null)
  const [exporting, setExporting] = useState(false)
  const [showExportModal, setShowExportModal] = useState(false)
  const [uploading, setUploading] = useState(false)
  const [dragActive, setDragActive] = useState(false)
  const [filterType, setFilterType] = useState<'all' | DocType>('all')
  const [searchQuery, setSearchQuery] = useState('')
  const [toasts, setToasts] = useState<ToastMessage[]>([])

  const fileInputRef = useRef<HTMLInputElement>(null)
  const wordEditorRef = useRef<WordEditorHandle>(null)
  const excelEditorRef = useRef<ExcelEditorHandle>(null)
  const pdfEditorRef = useRef<PdfEditorHandle>(null)

  // Keep latest mutable document content in refs so editing NEVER triggers App re-renders
  const activeDocRef = useRef<StoredDocument | null>(null)
  const docNameRef = useRef('')
  const latestDraftRef = useRef<{
    wordHtml?: string
    univerWorkbook?: Partial<IWorkbookData>
    pdfEdits?: PdfEditsData
  }>({})
  const autoSaveTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)

  activeDocRef.current = activeDoc
  docNameRef.current = docName

  const showToast = useCallback((text: string, kind: ToastMessage['kind'] = 'info') => {
    const id = Date.now() + Math.random()
    setToasts((prev) => [...prev, { id, text, kind }])
    setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id))
    }, 3200)
  }, [])

  const refreshDocList = useCallback(async () => {
    try {
      const list = await listDocuments()
      setDocs(list)
    } catch {
      showToast('读取本地文档列表失败', 'error')
    }
  }, [showToast])

  useEffect(() => {
    refreshDocList()
  }, [refreshDocList])

  const collectLatestDraft = useCallback(() => {
    const doc = activeDocRef.current
    if (!doc) return latestDraftRef.current
    if (doc.type === 'word' && wordEditorRef.current) {
      latestDraftRef.current = { wordHtml: wordEditorRef.current.getLatestHtml() }
    } else if (doc.type === 'excel' && excelEditorRef.current) {
      latestDraftRef.current = { univerWorkbook: excelEditorRef.current.getLatestData() }
    } else if (doc.type === 'pdf' && pdfEditorRef.current) {
      latestDraftRef.current = { pdfEdits: pdfEditorRef.current.getLatestEdits() }
    }
    return latestDraftRef.current
  }, [])

  /**
   * Fast draft persistence: writes ONLY metadata & lightweight draft JSON,
   * never re-writing originalFile blobs or reloading all docs on auto-save.
   */
  const persistActiveDraft = useCallback(
    async (silent = false, flushEditor = true) => {
      const target = activeDocRef.current
      if (!target) return
      if (autoSaveTimerRef.current) {
        clearTimeout(autoSaveTimerRef.current)
        autoSaveTimerRef.current = null
      }

      const draft = flushEditor ? collectLatestDraft() : latestDraftRef.current
      setSaving(true)
      try {
        const now = Date.now()
        const summary: DocumentSummary = {
          id: target.id,
          name: docNameRef.current || target.name,
          type: target.type,
          createdAt: target.createdAt,
          updatedAt: now,
          size: target.size,
        }
        await saveDocumentDraft(summary, draft)
        setLastSavedAt(now)
        setIsDirty(false)
        // Update local docs list in-place instead of scanning IndexedDB every auto-save
        setDocs((prev) => {
          const rest = prev.filter((d) => d.id !== summary.id)
          return [summary, ...rest]
        })
        if (!silent) showToast('已保存到浏览器本地存储', 'success')
      } catch {
        if (!silent) showToast('保存失败，请检查浏览器存储空间', 'error')
      } finally {
        setSaving(false)
      }
    },
    [collectLatestDraft, showToast],
  )

  const scheduleAutoSave = useCallback(() => {
    if (autoSaveTimerRef.current) clearTimeout(autoSaveTimerRef.current)
    autoSaveTimerRef.current = setTimeout(() => {
      persistActiveDraft(true, false)
    }, 1500)
  }, [persistActiveDraft])

  useEffect(() => {
    return () => {
      if (autoSaveTimerRef.current) clearTimeout(autoSaveTimerRef.current)
    }
  }, [])

  // Global Ctrl+S / Cmd+S shortcut
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's' && activeDocRef.current) {
        e.preventDefault()
        persistActiveDraft(false, true)
      }
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [persistActiveDraft])

  const openDocumentInEditor = useCallback((doc: StoredDocument) => {
    if (autoSaveTimerRef.current) {
      clearTimeout(autoSaveTimerRef.current)
      autoSaveTimerRef.current = null
    }
    let normalizedDoc = doc
    if (doc.type === 'excel' && !doc.univerWorkbook) {
      const migrated = doc.excelData
        ? legacyExcelToUniver(doc.excelData, doc.name)
        : createEmptyUniverWorkbook(doc.name)
      normalizedDoc = { ...doc, univerWorkbook: migrated }
    }
    latestDraftRef.current = {
      wordHtml: normalizedDoc.wordHtml,
      univerWorkbook: normalizedDoc.univerWorkbook,
      pdfEdits: normalizedDoc.pdfEdits,
    }
    setActiveDoc(normalizedDoc)
    setDocName(normalizedDoc.name)
    setLastSavedAt(normalizedDoc.updatedAt)
    setIsDirty(false)
  }, [])

  const handleOpenFile = async (file: File) => {
    const detected = detectDocType(file.name)
    if (detected === 'legacy-doc') {
      showToast('暂不支持旧版二进制 .doc 格式，请先另存为 .docx 后上传', 'error')
      return
    }
    if (!detected) {
      showToast('不支持的文件格式，请上传 .pdf、.docx、.xlsx、.xls 或 .csv 文件', 'error')
      return
    }

    setUploading(true)
    try {
      const buffer = await file.arrayBuffer()
      const now = Date.now()
      let newDoc: StoredDocument

      if (detected === 'word') {
        const wordHtml = await parseDocxToHtml(buffer)
        newDoc = {
          id: generateId('doc'),
          name: file.name,
          type: 'word',
          createdAt: now,
          updatedAt: now,
          size: file.size,
          originalFile: buffer,
          wordHtml,
        }
      } else if (detected === 'excel') {
        const univerWorkbook = await parseExcelFileToUniver(buffer, file.name)
        newDoc = {
          id: generateId('doc'),
          name: file.name,
          type: 'excel',
          createdAt: now,
          updatedAt: now,
          size: file.size,
          originalFile: buffer,
          univerWorkbook,
        }
      } else {
        const pdfEdits = await initPdfEdits(buffer)
        newDoc = {
          id: generateId('doc'),
          name: file.name,
          type: 'pdf',
          createdAt: now,
          updatedAt: now,
          size: file.size,
          originalFile: buffer,
          pdfEdits,
        }
      }

      await saveDocument(newDoc)
      await refreshDocList()
      openDocumentInEditor(newDoc)
      showToast(`已成功导入「${file.name}」`, 'success')
    } catch (err) {
      console.error(err)
      showToast(
        `解析文件失败：${err instanceof Error ? err.message : '请确认文件未损坏或加密'}`,
        'error',
      )
    } finally {
      setUploading(false)
    }
  }

  const handleOpenSavedDoc = async (id: string) => {
    const doc = await getDocument(id)
    if (!doc) {
      showToast('文档不存在或已被删除', 'error')
      return
    }
    openDocumentInEditor(doc)
  }

  const handleDeleteSavedDoc = async (id: string, name: string) => {
    await deleteDocument(id)
    if (activeDoc?.id === id) setActiveDoc(null)
    await refreshDocList()
    showToast(`已删除「${name}」`, 'info')
  }

  const handleCreateAndOpen = async (creator: () => StoredDocument | Promise<StoredDocument>) => {
    setUploading(true)
    try {
      const doc = await creator()
      await saveDocument(doc)
      await refreshDocList()
      openDocumentInEditor(doc)
      showToast(`已打开「${doc.name}」`, 'success')
    } catch (err) {
      console.error(err)
      showToast('创建文档失败', 'error')
    } finally {
      setUploading(false)
    }
  }

  const handleExportWithPermissions = async (permissions: ExportPermissions) => {
    const target = activeDocRef.current
    if (!target) return
    setExporting(true)
    try {
      const draft = collectLatestDraft()
      await persistActiveDraft(true, false)
      const currentName = docNameRef.current || target.name

      const permTags: string[] = []
      if (permissions.readMode === 'password') permTags.push('加密读取')
      if (permissions.writeMode === 'readonly') permTags.push('只读保护')
      const permSuffix = permTags.length > 0 ? `（${permTags.join(' + ')}）` : ''

      if (target.type === 'word') {
        const blob = await exportHtmlToDocxBlob(draft.wordHtml || '', permissions)
        const filename = ensureExtension(currentName, '.docx')
        downloadBlob(blob, filename)
        showToast(`已导出 ${filename}${permSuffix}`, 'success')
      } else if (target.type === 'excel' && draft.univerWorkbook) {
        const blob = await exportUniverToXlsxBlob(draft.univerWorkbook, permissions)
        const filename = ensureExtension(currentName, '.xlsx')
        downloadBlob(blob, filename)
        showToast(`已导出 ${filename}${permSuffix}`, 'success')
      } else if (target.type === 'pdf' && target.originalFile && draft.pdfEdits) {
        const blob = await exportEditedPdfBlob(target.originalFile, draft.pdfEdits, permissions)
        const filename = ensureExtension(currentName, '.pdf')
        downloadBlob(blob, filename)
        showToast(`已导出 ${filename}${permSuffix}`, 'success')
      }
      setShowExportModal(false)
    } catch (err) {
      console.error(err)
      showToast(`导出失败：${err instanceof Error ? err.message : '未知错误'}`, 'error')
    } finally {
      setExporting(false)
    }
  }

  const handleMarkDirty = useCallback(() => {
    setIsDirty((prev) => (prev ? prev : true))
  }, [])

  const handleWordDirtyChange = useCallback(
    (wordHtml: string) => {
      latestDraftRef.current = { wordHtml }
      setIsDirty(true)
      scheduleAutoSave()
    },
    [scheduleAutoSave],
  )

  const handleExcelDirtyChange = useCallback(
    (univerWorkbook: Partial<IWorkbookData>) => {
      latestDraftRef.current = { univerWorkbook }
      setIsDirty(true)
      scheduleAutoSave()
    },
    [scheduleAutoSave],
  )

  const handleExportCsv = useCallback(() => {
    const target = activeDocRef.current
    if (!target || target.type !== 'excel') return
    const draft = collectLatestDraft()
    if (!draft.univerWorkbook) return
    const filename = ensureExtension(docNameRef.current || target.name, '.csv')
    downloadBlob(exportUniverToCsvBlob(draft.univerWorkbook), filename)
    showToast(`已导出 ${filename}`, 'success')
  }, [collectLatestDraft, showToast])

  const handlePdfDirtyChange = useCallback(
    (pdfEdits: PdfEditsData) => {
      latestDraftRef.current = { pdfEdits }
      setIsDirty(true)
      scheduleAutoSave()
    },
    [scheduleAutoSave],
  )

  const filteredDocs = useMemo(() => {
    const q = searchQuery.trim().toLowerCase()
    return docs.filter((d) => {
      if (filterType !== 'all' && d.type !== filterType) return false
      if (q && !d.name.toLowerCase().includes(q)) return false
      return true
    })
  }, [docs, filterType, searchQuery])

  const exportExtLabel =
    activeDoc?.type === 'pdf' ? '.pdf' : activeDoc?.type === 'word' ? '.docx' : '.xlsx'

  return (
    <div className="h-screen flex flex-col bg-slate-100 text-slate-800 overflow-hidden">
      {/* Hidden File Input */}
      <input
        ref={fileInputRef}
        type="file"
        accept=".pdf,.docx,.xlsx,.xls,.csv"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0]
          if (f) handleOpenFile(f)
          e.target.value = ''
        }}
      />

      {/* Top Navigation Header */}
      <header className="no-print h-14 bg-white border-b border-slate-200 px-4 flex items-center justify-between shrink-0 z-30">
        <div className="flex items-center gap-3 min-w-0">
          {activeDoc ? (
            <>
              <button
                type="button"
                onClick={async () => {
                  await persistActiveDraft(true, true)
                  setActiveDoc(null)
                }}
                className="p-1.5 rounded-lg text-slate-500 hover:text-slate-900 hover:bg-slate-100 transition-colors"
                title="返回文档工作台"
              >
                <ArrowLeft className="w-4 h-4" />
              </button>
              <DocTypeBadge type={activeDoc.type} />
              <input
                type="text"
                value={docName}
                onChange={(e) => {
                  setDocName(e.target.value)
                  setIsDirty(true)
                  scheduleAutoSave()
                }}
                className="text-sm font-semibold text-slate-800 bg-transparent border border-transparent hover:border-slate-200 focus:border-blue-400 focus:bg-white rounded px-2 py-1 outline-none w-56 sm:w-72 truncate"
                title="点击修改文档名称"
              />
              <div className="hidden md:flex items-center gap-1.5 text-xs text-slate-400 ml-1">
                {saving ? (
                  <>
                    <Loader2 className="w-3.5 h-3.5 animate-spin text-blue-500" />
                    <span>保存中…</span>
                  </>
                ) : isDirty ? (
                  <>
                    <Clock className="w-3.5 h-3.5 text-amber-500" />
                    <span className="text-amber-600">有未保存修改</span>
                  </>
                ) : lastSavedAt ? (
                  <>
                    <CheckCircle2 className="w-3.5 h-3.5 text-emerald-500" />
                    <span>已保存 {formatTimeShort(lastSavedAt)}</span>
                  </>
                ) : null}
              </div>
            </>
          ) : (
            <div className="flex items-center gap-2.5">
              <div className="w-8 h-8 rounded-lg bg-gradient-to-br from-blue-600 to-indigo-600 flex items-center justify-center text-white font-bold text-sm shadow-xs">
                DS
              </div>
              <div>
                <div className="text-sm font-bold text-slate-900 leading-tight">DocStudio</div>
                <div className="text-[11px] text-slate-400 leading-tight">
                  PDF · Word · Excel 在线编辑与导出
                </div>
              </div>
            </div>
          )}
        </div>

        <div className="flex items-center gap-2">
          <button
            type="button"
            disabled={uploading}
            onClick={() => fileInputRef.current?.click()}
            className="px-3 py-1.5 rounded-lg text-xs font-medium border border-slate-200 bg-white text-slate-700 hover:bg-slate-50 flex items-center gap-1.5 transition-colors"
          >
            {uploading ? (
              <Loader2 className="w-3.5 h-3.5 animate-spin" />
            ) : (
              <Upload className="w-3.5 h-3.5" />
            )}
            上传文件
          </button>

          {activeDoc && (
            <>
              {activeDoc.type === 'excel' && (
                <button
                  type="button"
                  onClick={handleExportCsv}
                  className="px-2.5 py-1.5 rounded-lg text-xs font-medium border border-slate-200 bg-white text-slate-600 hover:bg-slate-50 flex items-center gap-1 transition-colors"
                  title="导出首个工作表为 CSV"
                >
                  <Download className="w-3.5 h-3.5" />
                  CSV
                </button>
              )}
              <button
                type="button"
                disabled={saving}
                onClick={() => persistActiveDraft(false, true)}
                className="px-3 py-1.5 rounded-lg text-xs font-medium border border-slate-200 bg-white text-slate-700 hover:bg-slate-50 flex items-center gap-1.5 transition-colors"
                title="保存到浏览器本地 (Ctrl+S)"
              >
                <Save className="w-3.5 h-3.5" />
                保存草稿
              </button>
              <button
                type="button"
                disabled={exporting}
                onClick={() => setShowExportModal(true)}
                className={`px-3.5 py-1.5 rounded-lg text-xs font-semibold text-white flex items-center gap-1.5 shadow-xs transition-colors ${
                  activeDoc.type === 'pdf'
                    ? 'bg-rose-600 hover:bg-rose-700'
                    : activeDoc.type === 'word'
                    ? 'bg-blue-600 hover:bg-blue-700'
                    : 'bg-emerald-600 hover:bg-emerald-700'
                }`}
              >
                {exporting ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <Download className="w-3.5 h-3.5" />
                )}
                导出 {exportExtLabel}
              </button>
            </>
          )}
        </div>
      </header>

      {/* Main Content Area */}
      {activeDoc ? (
        <main className="flex-1 flex flex-col min-h-0">
          {activeDoc.type === 'word' && (
            <WordEditor
              key={activeDoc.id}
              ref={wordEditorRef}
              docId={activeDoc.id}
              docName={docName}
              initialHtml={activeDoc.wordHtml || '<p></p>'}
              onDirtyChange={handleWordDirtyChange}
              onMarkDirty={handleMarkDirty}
            />
          )}
          {activeDoc.type === 'excel' && activeDoc.univerWorkbook && (
            <ExcelEditor
              key={activeDoc.id}
              ref={excelEditorRef}
              docId={activeDoc.id}
              docName={docName}
              initialData={activeDoc.univerWorkbook}
              onDirtyChange={handleExcelDirtyChange}
              onMarkDirty={handleMarkDirty}
            />
          )}
          {activeDoc.type === 'pdf' && activeDoc.originalFile && activeDoc.pdfEdits && (
            <PdfEditor
              key={activeDoc.id}
              ref={pdfEditorRef}
              docId={activeDoc.id}
              originalFile={activeDoc.originalFile}
              initialEdits={activeDoc.pdfEdits}
              onDirtyChange={handlePdfDirtyChange}
              onMarkDirty={handleMarkDirty}
            />
          )}
        </main>
      ) : (
        <main className="flex-1 overflow-y-auto px-4 py-8">
          <div className="max-w-5xl mx-auto space-y-8">
            {/* Upload Hero Card */}
            <div
              onDragOver={(e) => {
                e.preventDefault()
                setDragActive(true)
              }}
              onDragLeave={() => setDragActive(false)}
              onDrop={(e) => {
                e.preventDefault()
                setDragActive(false)
                const file = e.dataTransfer.files?.[0]
                if (file) handleOpenFile(file)
              }}
              onClick={() => fileInputRef.current?.click()}
              className={`rounded-2xl border-2 border-dashed p-10 text-center cursor-pointer transition-all bg-white shadow-xs ${
                dragActive
                  ? 'border-blue-500 bg-blue-50/50 scale-[1.005]'
                  : 'border-slate-300 hover:border-blue-400 hover:bg-slate-50/40'
              }`}
            >
              <div className="w-14 h-14 mx-auto rounded-2xl bg-blue-50 text-blue-600 flex items-center justify-center mb-4">
                {uploading ? (
                  <Loader2 className="w-7 h-7 animate-spin" />
                ) : (
                  <Upload className="w-7 h-7" />
                )}
              </div>
              <h1 className="text-xl font-bold text-slate-900">
                拖拽或点击上传 PDF、Word、Excel 文档在线编辑
              </h1>
              <p className="text-sm text-slate-500 mt-2">
                支持 <span className="font-medium text-rose-600">.pdf</span>、
                <span className="font-medium text-blue-600">.docx</span>、
                <span className="font-medium text-emerald-600">.xlsx / .xls / .csv</span>{' '}
                ，编辑完成后一键导出原格式文件
              </p>
              <div className="mt-4 inline-flex items-center gap-1.5 text-xs text-slate-500 bg-slate-100 px-3 py-1.5 rounded-full">
                <ShieldCheck className="w-3.5 h-3.5 text-emerald-600" />
                纯浏览器本地解析与导出 · 文档自动保存在本地 IndexedDB，不上传外部服务器
              </div>
            </div>

            {/* Quick Start & Sample Templates */}
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              <div className="bg-white rounded-xl border border-slate-200 p-5">
                <div className="text-xs font-semibold text-slate-400 uppercase tracking-wider mb-3 flex items-center gap-1.5">
                  <Plus className="w-3.5 h-3.5" /> 新建空白文档
                </div>
                <div className="flex flex-wrap gap-2">
                  <button
                    type="button"
                    onClick={() => handleCreateAndOpen(() => createBlankPdfDocument())}
                    className="flex-1 px-3 py-2.5 rounded-lg border border-rose-200 bg-rose-50/50 hover:bg-rose-50 text-rose-700 text-xs font-medium flex items-center justify-center gap-1.5 transition-colors"
                  >
                    <FileType2 className="w-4 h-4" />
                    空白 PDF
                  </button>
                  <button
                    type="button"
                    onClick={() => handleCreateAndOpen(() => createBlankWordDocument())}
                    className="flex-1 px-3 py-2.5 rounded-lg border border-blue-200 bg-blue-50/50 hover:bg-blue-50 text-blue-700 text-xs font-medium flex items-center justify-center gap-1.5 transition-colors"
                  >
                    <FileText className="w-4 h-4" />
                    空白 Word
                  </button>
                  <button
                    type="button"
                    onClick={() => handleCreateAndOpen(() => createBlankExcelDocument())}
                    className="flex-1 px-3 py-2.5 rounded-lg border border-emerald-200 bg-emerald-50/50 hover:bg-emerald-50 text-emerald-700 text-xs font-medium flex items-center justify-center gap-1.5 transition-colors"
                  >
                    <FileSpreadsheet className="w-4 h-4" />
                    空白 Excel
                  </button>
                </div>
              </div>

              <div className="bg-white rounded-xl border border-slate-200 p-5">
                <div className="text-xs font-semibold text-slate-400 uppercase tracking-wider mb-3 flex items-center gap-1.5">
                  <Sparkles className="w-3.5 h-3.5 text-amber-500" /> 一键加载示例体验
                </div>
                <div className="flex flex-wrap gap-2">
                  <button
                    type="button"
                    onClick={() => handleCreateAndOpen(createSamplePdfDocument)}
                    className="flex-1 px-3 py-2.5 rounded-lg border border-rose-200 bg-rose-50/40 hover:bg-rose-50 text-rose-700 text-xs font-medium flex items-center justify-center gap-1.5 transition-colors"
                  >
                    <FileType2 className="w-4 h-4" /> 示例 PDF
                  </button>
                  <button
                    type="button"
                    onClick={() => handleCreateAndOpen(createSampleWordDocument)}
                    className="flex-1 px-3 py-2.5 rounded-lg border border-blue-200 bg-blue-50/40 hover:bg-blue-50 text-blue-700 text-xs font-medium flex items-center justify-center gap-1.5 transition-colors"
                  >
                    <FileText className="w-4 h-4" /> 示例 Word
                  </button>
                  <button
                    type="button"
                    onClick={() => handleCreateAndOpen(createSampleExcelDocument)}
                    className="flex-1 px-3 py-2.5 rounded-lg border border-emerald-200 bg-emerald-50/40 hover:bg-emerald-50 text-emerald-700 text-xs font-medium flex items-center justify-center gap-1.5 transition-colors"
                  >
                    <FileSpreadsheet className="w-4 h-4" /> 示例 Excel
                  </button>
                </div>
              </div>
            </div>

            {/* Local Saved Documents List */}
            <section className="bg-white rounded-xl border border-slate-200 overflow-hidden">
              <div className="px-5 py-4 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-center gap-2">
                  <FolderOpen className="w-4 h-4 text-slate-500" />
                  <h2 className="text-sm font-semibold text-slate-800">
                    本地已保存文档 ({docs.length})
                  </h2>
                </div>

                <div className="flex items-center gap-2 flex-wrap">
                  <div className="flex bg-slate-100 rounded-lg p-0.5 text-xs">
                    {(['all', 'pdf', 'word', 'excel'] as const).map((t) => (
                      <button
                        key={t}
                        type="button"
                        onClick={() => setFilterType(t)}
                        className={`px-2.5 py-1 rounded-md font-medium transition-colors ${
                          filterType === t
                            ? 'bg-white text-slate-800 shadow-xs'
                            : 'text-slate-500 hover:text-slate-800'
                        }`}
                      >
                        {t === 'all' ? '全部' : t.toUpperCase()}
                      </button>
                    ))}
                  </div>

                  <div className="relative flex items-center">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5" />
                    <input
                      type="text"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      placeholder="搜索文件名…"
                      className="pl-7 pr-3 py-1.5 text-xs border border-slate-200 rounded-lg w-44 focus:outline-none focus:border-blue-400"
                    />
                  </div>
                </div>
              </div>

              {filteredDocs.length === 0 ? (
                <div className="py-14 text-center text-sm text-slate-400">
                  {docs.length === 0
                    ? '暂无保存的文档，请上传本地文件或点击上方「示例」快速体验'
                    : '没有匹配的文档'}
                </div>
              ) : (
                <div className="divide-y divide-slate-100">
                  {filteredDocs.map((item) => (
                    <div
                      key={item.id}
                      onClick={() => handleOpenSavedDoc(item.id)}
                      className="px-5 py-3.5 flex items-center justify-between gap-4 hover:bg-slate-50 cursor-pointer transition-colors group"
                    >
                      <div className="flex items-center gap-3 min-w-0">
                        <DocTypeBadge type={item.type} />
                        <div className="min-w-0">
                          <div className="text-sm font-medium text-slate-800 truncate group-hover:text-blue-600">
                            {item.name}
                          </div>
                          <div className="text-xs text-slate-400 mt-0.5 flex items-center gap-3">
                            <span>{formatFileSize(item.size)}</span>
                            <span>上次编辑：{formatTimestamp(item.updatedAt)}</span>
                          </div>
                        </div>
                      </div>

                      <div
                        className="flex items-center gap-2 shrink-0"
                        onClick={(e) => e.stopPropagation()}
                      >
                        <button
                          type="button"
                          onClick={() => handleOpenSavedDoc(item.id)}
                          className="px-3 py-1.5 rounded-md text-xs font-medium bg-slate-100 text-slate-700 hover:bg-blue-50 hover:text-blue-700 transition-colors"
                        >
                          继续编辑
                        </button>
                        <button
                          type="button"
                          onClick={() => handleDeleteSavedDoc(item.id, item.name)}
                          className="p-1.5 rounded-md text-slate-400 hover:text-red-600 hover:bg-red-50 transition-colors"
                          title="删除本地草稿"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </section>
          </div>
        </main>
      )}

      {showExportModal && activeDoc && (
        <ExportPermissionModal
          docName={docName || activeDoc.name}
          docType={activeDoc.type}
          exporting={exporting}
          onConfirm={handleExportWithPermissions}
          onClose={() => setShowExportModal(false)}
        />
      )}

      {/* Toast Notifications */}
      <div className="fixed bottom-5 right-5 z-50 flex flex-col gap-2 pointer-events-none">
        {toasts.map((t) => (
          <div
            key={t.id}
            className={`px-4 py-2.5 rounded-lg shadow-lg text-xs font-medium text-white flex items-center gap-2 ${
              t.kind === 'success'
                ? 'bg-emerald-600'
                : t.kind === 'error'
                ? 'bg-red-600'
                : 'bg-slate-800'
            }`}
          >
            {t.text}
          </div>
        ))}
      </div>
    </div>
  )
}
