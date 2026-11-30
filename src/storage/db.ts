import type { IWorkbookData } from '@univerjs/presets'
import type {
  DocumentSummary,
  ExcelWorkbookData,
  PdfEditsData,
  StoredDocument,
} from '../types'

const DB_NAME = 'doc-studio-db'
const DB_VERSION = 2

const LEGACY_STORE = 'documents'
const META_STORE = 'doc_meta'
const DRAFT_STORE = 'doc_drafts'
const FILE_STORE = 'doc_files'

interface StoredDraft {
  id: string
  wordHtml?: string
  excelData?: ExcelWorkbookData
  univerWorkbook?: Partial<IWorkbookData>
  pdfEdits?: PdfEditsData
}

interface StoredBinaryFile {
  id: string
  buffer: ArrayBuffer
}

let cachedDbPromise: Promise<IDBDatabase> | null = null

function openDatabase(): Promise<IDBDatabase> {
  if (cachedDbPromise) return cachedDbPromise

  cachedDbPromise = new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VERSION)

    req.onupgradeneeded = (event) => {
      const db = req.result
      const tx = req.transaction!

      if (!db.objectStoreNames.contains(META_STORE)) {
        const meta = db.createObjectStore(META_STORE, { keyPath: 'id' })
        meta.createIndex('updatedAt', 'updatedAt', { unique: false })
      }
      if (!db.objectStoreNames.contains(DRAFT_STORE)) {
        db.createObjectStore(DRAFT_STORE, { keyPath: 'id' })
      }
      if (!db.objectStoreNames.contains(FILE_STORE)) {
        db.createObjectStore(FILE_STORE, { keyPath: 'id' })
      }

      // Migrate v1 records into separated stores without data loss
      if (event.oldVersion < 2 && db.objectStoreNames.contains(LEGACY_STORE)) {
        const legacyStore = tx.objectStore(LEGACY_STORE)
        const metaStore = tx.objectStore(META_STORE)
        const draftStore = tx.objectStore(DRAFT_STORE)
        const fileStore = tx.objectStore(FILE_STORE)

        const cursorReq = legacyStore.openCursor()
        cursorReq.onsuccess = () => {
          const cursor = cursorReq.result
          if (!cursor) return
          const doc = cursor.value as StoredDocument
          const summary: DocumentSummary = {
            id: doc.id,
            name: doc.name,
            type: doc.type,
            createdAt: doc.createdAt,
            updatedAt: doc.updatedAt,
            size: doc.size,
          }
          metaStore.put(summary)
          draftStore.put({
            id: doc.id,
            wordHtml: doc.wordHtml,
            excelData: doc.excelData,
            pdfEdits: doc.pdfEdits,
          } satisfies StoredDraft)
          if (doc.originalFile) {
            fileStore.put({ id: doc.id, buffer: doc.originalFile } satisfies StoredBinaryFile)
          }
          cursor.continue()
        }
      }
    }

    req.onsuccess = () => {
      const db = req.result
      db.onclose = () => {
        cachedDbPromise = null
      }
      db.onversionchange = () => {
        db.close()
        cachedDbPromise = null
      }
      resolve(db)
    }

    req.onerror = () => {
      cachedDbPromise = null
      reject(req.error)
    }
  })

  return cachedDbPromise
}

/**
 * Save a newly created or uploaded document (including its immutable binary originalFile once).
 */
export async function saveDocument(doc: StoredDocument): Promise<void> {
  const db = await openDatabase()
  return new Promise((resolve, reject) => {
    const stores = doc.originalFile ? [META_STORE, DRAFT_STORE, FILE_STORE] : [META_STORE, DRAFT_STORE]
    const tx = db.transaction(stores, 'readwrite')

    const summary: DocumentSummary = {
      id: doc.id,
      name: doc.name,
      type: doc.type,
      createdAt: doc.createdAt,
      updatedAt: doc.updatedAt,
      size: doc.size,
    }
    tx.objectStore(META_STORE).put(summary)

    const draft: StoredDraft = {
      id: doc.id,
      wordHtml: doc.wordHtml,
      excelData: doc.excelData,
      univerWorkbook: doc.univerWorkbook,
      pdfEdits: doc.pdfEdits,
    }
    tx.objectStore(DRAFT_STORE).put(draft)

    if (doc.originalFile) {
      tx.objectStore(FILE_STORE).put({
        id: doc.id,
        buffer: doc.originalFile,
      } satisfies StoredBinaryFile)
    }

    tx.oncomplete = () => resolve()
    tx.onerror = () => reject(tx.error)
  })
}

/**
 * Fast auto-save path: updates ONLY metadata & lightweight draft JSON,
 * NEVER re-copying the multi-megabyte originalFile ArrayBuffer.
 */
export async function saveDocumentDraft(
  summary: DocumentSummary,
  draftData: Pick<StoredDocument, 'wordHtml' | 'excelData' | 'univerWorkbook' | 'pdfEdits'>,
): Promise<void> {
  const db = await openDatabase()
  return new Promise((resolve, reject) => {
    const tx = db.transaction([META_STORE, DRAFT_STORE], 'readwrite')
    tx.objectStore(META_STORE).put(summary)
    tx.objectStore(DRAFT_STORE).put({
      id: summary.id,
      wordHtml: draftData.wordHtml,
      excelData: draftData.excelData,
      univerWorkbook: draftData.univerWorkbook,
      pdfEdits: draftData.pdfEdits,
    } satisfies StoredDraft)
    tx.oncomplete = () => resolve()
    tx.onerror = () => reject(tx.error)
  })
}

export async function getDocument(id: string): Promise<StoredDocument | undefined> {
  const db = await openDatabase()
  return new Promise((resolve, reject) => {
    const tx = db.transaction([META_STORE, DRAFT_STORE, FILE_STORE], 'readonly')
    const metaReq = tx.objectStore(META_STORE).get(id)
    const draftReq = tx.objectStore(DRAFT_STORE).get(id)
    const fileReq = tx.objectStore(FILE_STORE).get(id)

    tx.oncomplete = () => {
      const meta = metaReq.result as DocumentSummary | undefined
      if (!meta) {
        resolve(undefined)
        return
      }
      const draft = (draftReq.result as StoredDraft | undefined) || { id }
      const fileRec = fileReq.result as StoredBinaryFile | undefined
      resolve({
        ...meta,
        wordHtml: draft.wordHtml,
        excelData: draft.excelData,
        univerWorkbook: draft.univerWorkbook,
        pdfEdits: draft.pdfEdits,
        originalFile: fileRec?.buffer,
      })
    }
    tx.onerror = () => reject(tx.error)
  })
}

/**
 * Reads ONLY tiny metadata records — never loads binary files or document bodies into memory.
 */
export async function listDocuments(): Promise<DocumentSummary[]> {
  const db = await openDatabase()
  return new Promise((resolve, reject) => {
    const tx = db.transaction(META_STORE, 'readonly')
    const req = tx.objectStore(META_STORE).getAll()
    req.onsuccess = () => {
      const items = (req.result as DocumentSummary[]).sort((a, b) => b.updatedAt - a.updatedAt)
      resolve(items)
    }
    req.onerror = () => reject(req.error)
  })
}

export async function deleteDocument(id: string): Promise<void> {
  const db = await openDatabase()
  return new Promise((resolve, reject) => {
    const stores = db.objectStoreNames.contains(LEGACY_STORE)
      ? [META_STORE, DRAFT_STORE, FILE_STORE, LEGACY_STORE]
      : [META_STORE, DRAFT_STORE, FILE_STORE]
    const tx = db.transaction(stores, 'readwrite')
    tx.objectStore(META_STORE).delete(id)
    tx.objectStore(DRAFT_STORE).delete(id)
    tx.objectStore(FILE_STORE).delete(id)
    if (db.objectStoreNames.contains(LEGACY_STORE)) {
      tx.objectStore(LEGACY_STORE).delete(id)
    }
    tx.oncomplete = () => resolve()
    tx.onerror = () => reject(tx.error)
  })
}

export function generateId(prefix = 'doc'): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return `${prefix}_${crypto.randomUUID()}`
  }
  return `${prefix}_${Date.now()}_${Math.random().toString(36).slice(2, 9)}`
}
