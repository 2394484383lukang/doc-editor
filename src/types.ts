import type { IWorkbookData } from '@univerjs/presets'

export type DocType = 'pdf' | 'word' | 'excel'

export interface ExportPermissions {
  /** 读权限：public=公开可读，password=需打开密码才可读取 */
  readMode: 'public' | 'password'
  readPassword: string
  /** 写权限：writable=允许编辑，readonly=只读保护（限制修改） */
  writeMode: 'writable' | 'readonly'
  writePassword: string
  /** PDF 附加权限（启用读或写保护时生效） */
  allowPrint: boolean
  allowCopy: boolean
}

export const DEFAULT_EXPORT_PERMISSIONS: ExportPermissions = {
  readMode: 'public',
  readPassword: '',
  writeMode: 'writable',
  writePassword: '',
  allowPrint: true,
  allowCopy: true,
}

export interface ExcelCellStyle {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  color?: string
  bgColor?: string
  align?: 'left' | 'center' | 'right'
  fontSize?: number
}

export interface ExcelCellData {
  value: string
  style?: ExcelCellStyle
}

export interface ExcelSheetData {
  id: string
  name: string
  rows: number
  cols: number
  colWidths: Record<number, number>
  cells: Record<string, ExcelCellData>
}

export interface ExcelWorkbookData {
  activeSheetIndex: number
  sheets: ExcelSheetData[]
}

export interface PdfTextAnnotation {
  id: string
  type: 'text'
  /** Normalized 0..1 coordinates relative to displayed page */
  x: number
  y: number
  width: number
  height: number
  text: string
  /** Font size in CSS pixels at base width 800px */
  fontSize: number
  color: string
  bold?: boolean
  bgColor?: string
}

export interface PdfWhiteoutAnnotation {
  id: string
  type: 'whiteout'
  x: number
  y: number
  width: number
  height: number
  fillColor: string
}

export interface PdfRectAnnotation {
  id: string
  type: 'rect'
  x: number
  y: number
  width: number
  height: number
  strokeColor: string
  strokeWidth: number
  fillColor?: string
}

export interface PdfPathAnnotation {
  id: string
  type: 'pen' | 'highlight'
  points: Array<{ x: number; y: number }>
  color: string
  strokeWidth: number
}

export interface PdfImageAnnotation {
  id: string
  type: 'image'
  x: number
  y: number
  width: number
  height: number
  dataUrl: string
}

export type PdfAnnotation =
  | PdfTextAnnotation
  | PdfWhiteoutAnnotation
  | PdfRectAnnotation
  | PdfPathAnnotation
  | PdfImageAnnotation

export interface PdfPageState {
  id: string
  /** 0-based index in the original uploaded PDF */
  originalPageIndex: number
  /** Additional clockwise rotation in degrees: 0 | 90 | 180 | 270 */
  rotation: number
  annotations: PdfAnnotation[]
}

export interface PdfEditsData {
  pages: PdfPageState[]
}

export interface StoredDocument {
  id: string
  name: string
  type: DocType
  createdAt: number
  updatedAt: number
  size: number
  originalFile?: ArrayBuffer
  wordHtml?: string
  /** Legacy self-built grid data kept for seamless migration of existing IndexedDB drafts */
  excelData?: ExcelWorkbookData
  /** Full Univer Sheets workbook snapshot */
  univerWorkbook?: Partial<IWorkbookData>
  pdfEdits?: PdfEditsData
}

export type DocumentSummary = Omit<
  StoredDocument,
  'originalFile' | 'wordHtml' | 'excelData' | 'univerWorkbook' | 'pdfEdits'
>
