import mammoth from 'mammoth'
import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  ImageRun,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  UnderlineType,
  WidthType,
} from 'docx'
import type { ExportPermissions } from '../types'
import { applyDocxReadOnlyProtection, encryptOoxmlAgile } from './ooxmlCrypto'

export async function parseDocxToHtml(arrayBuffer: ArrayBuffer): Promise<string> {
  const result = await mammoth.convertToHtml(
    { arrayBuffer },
    {
      convertImage: mammoth.images.imgElement(async (image) => {
        const base64 = await image.read('base64')
        return {
          src: `data:${image.contentType};base64,${base64}`,
        }
      }),
    },
  )
  return result.value || '<p></p>'
}

const DEFAULT_TEXT_COLOR = '000000'
const DEFAULT_FONT = 'Microsoft YaHei'

interface InlineFormat {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  color?: string
  highlight?: string
}

function cssColorToHex(color: string | null | undefined): string | undefined {
  if (!color) return undefined
  const trimmed = color.trim()
  if (trimmed.startsWith('#')) {
    const hex = trimmed.slice(1)
    if (hex.length === 3) {
      return hex
        .split('')
        .map((c) => c + c)
        .join('')
        .toUpperCase()
    }
    if (hex.length === 6) return hex.toUpperCase()
  }
  const rgbMatch = trimmed.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i)
  if (rgbMatch) {
    const [r, g, b] = [Number(rgbMatch[1]), Number(rgbMatch[2]), Number(rgbMatch[3])]
    return [r, g, b]
      .map((n) => Math.max(0, Math.min(255, n)).toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase()
  }
  return undefined
}

function getAlignment(el: HTMLElement): (typeof AlignmentType)[keyof typeof AlignmentType] | undefined {
  const align = el.style?.textAlign?.toLowerCase()
  if (align === 'center') return AlignmentType.CENTER
  if (align === 'right') return AlignmentType.RIGHT
  if (align === 'justify') return AlignmentType.JUSTIFIED
  if (align === 'left') return AlignmentType.LEFT
  return undefined
}

function dataUrlToUint8Array(dataUrl: string): Uint8Array | null {
  try {
    const parts = dataUrl.split(',')
    if (parts.length < 2) return null
    const binary = atob(parts[1])
    const bytes = new Uint8Array(binary.length)
    for (let i = 0; i < binary.length; i++) {
      bytes[i] = binary.charCodeAt(i)
    }
    return bytes
  } catch {
    return null
  }
}

async function getImageDimensions(dataUrl: string): Promise<{ width: number; height: number }> {
  return new Promise((resolve) => {
    const img = new Image()
    img.onload = () => {
      const maxWidth = 520
      let w = img.naturalWidth || 300
      let h = img.naturalHeight || 200
      if (w > maxWidth) {
        const ratio = maxWidth / w
        w = maxWidth
        h = Math.round(h * ratio)
      }
      resolve({ width: w, height: h })
    }
    img.onerror = () => resolve({ width: 320, height: 200 })
    img.src = dataUrl
  })
}

async function extractRuns(
  node: Node,
  format: InlineFormat = {},
): Promise<Array<TextRun | ImageRun>> {
  const runs: Array<TextRun | ImageRun> = []

  if (node.nodeType === Node.TEXT_NODE) {
    const text = node.textContent ?? ''
    if (text.length > 0) {
      runs.push(
        new TextRun({
          text,
          bold: format.bold,
          italics: format.italic,
          underline: format.underline ? { type: UnderlineType.SINGLE } : undefined,
          strike: format.strike,
          color: format.color || DEFAULT_TEXT_COLOR,
          shading: format.highlight
            ? { type: ShadingType.CLEAR, fill: format.highlight }
            : undefined,
        }),
      )
    }
    return runs
  }

  if (node.nodeType !== Node.ELEMENT_NODE) return runs

  const el = node as HTMLElement
  const tag = el.tagName.toLowerCase()

  if (tag === 'br') {
    runs.push(new TextRun({ break: 1 }))
    return runs
  }

  if (tag === 'img') {
    const src = el.getAttribute('src') || ''
    if (src.startsWith('data:image/')) {
      const data = dataUrlToUint8Array(src)
      if (data) {
        const { width, height } = await getImageDimensions(src)
        runs.push(
          new ImageRun({
            data,
            transformation: { width, height },
          }),
        )
      }
    }
    return runs
  }

  const nextFormat: InlineFormat = { ...format }
  if (tag === 'strong' || tag === 'b') nextFormat.bold = true
  if (tag === 'em' || tag === 'i') nextFormat.italic = true
  if (tag === 'u') nextFormat.underline = true
  if (tag === 's' || tag === 'del' || tag === 'strike') nextFormat.strike = true
  if (tag === 'mark') {
    nextFormat.highlight = cssColorToHex(el.style?.backgroundColor) || 'FEF08A'
  }
  if (el.style?.color) {
    nextFormat.color = cssColorToHex(el.style.color) || nextFormat.color
  }
  if (el.style?.backgroundColor && tag !== 'mark') {
    nextFormat.highlight = cssColorToHex(el.style.backgroundColor) || nextFormat.highlight
  }
  if (el.style?.fontWeight === 'bold' || Number(el.style?.fontWeight) >= 600) {
    nextFormat.bold = true
  }

  for (const child of Array.from(el.childNodes)) {
    const childRuns = await extractRuns(child, nextFormat)
    runs.push(...childRuns)
  }

  return runs
}

async function convertTable(tableEl: HTMLElement): Promise<Table> {
  const trEls = Array.from(tableEl.querySelectorAll(':scope > tr, :scope > thead > tr, :scope > tbody > tr'))
  const rows: TableRow[] = []

  for (const tr of trEls) {
    const cellEls = Array.from(tr.children).filter(
      (c) => c.tagName.toLowerCase() === 'td' || c.tagName.toLowerCase() === 'th',
    ) as HTMLElement[]

    const cells: TableCell[] = []
    for (const cellEl of cellEls) {
      const isHeader = cellEl.tagName.toLowerCase() === 'th'
      const cellParagraphs: Paragraph[] = []
      const blockChildren = Array.from(cellEl.children).filter((c) =>
        ['p', 'h1', 'h2', 'h3', 'ul', 'ol'].includes(c.tagName.toLowerCase()),
      )

      if (blockChildren.length > 0) {
        for (const child of blockChildren) {
          const runs = await extractRuns(child, { bold: isHeader || undefined })
          cellParagraphs.push(
            new Paragraph({
              children: runs.length > 0 ? runs : [new TextRun('')],
              alignment: getAlignment(child as HTMLElement),
              spacing: { before: 40, after: 40 },
            }),
          )
        }
      } else {
        const runs = await extractRuns(cellEl, { bold: isHeader || undefined })
        cellParagraphs.push(
          new Paragraph({
            children: runs.length > 0 ? runs : [new TextRun('')],
            spacing: { before: 40, after: 40 },
          }),
        )
      }

      cells.push(
        new TableCell({
          children: cellParagraphs,
          shading: isHeader
            ? { type: ShadingType.CLEAR, fill: 'F1F5F9' }
            : undefined,
          margins: { top: 80, bottom: 80, left: 120, right: 120 },
        }),
      )
    }

    if (cells.length > 0) {
      rows.push(new TableRow({ children: cells }))
    }
  }

  return new Table({
    rows:
      rows.length > 0
        ? rows
        : [new TableRow({ children: [new TableCell({ children: [new Paragraph('')] })] })],
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
      left: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
      right: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
      insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
      insideVertical: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
    },
  })
}

async function convertBlockNodes(parent: HTMLElement): Promise<Array<Paragraph | Table>> {
  const blocks: Array<Paragraph | Table> = []

  for (const node of Array.from(parent.childNodes)) {
    if (node.nodeType === Node.TEXT_NODE) {
      const txt = node.textContent?.trim()
      if (txt) {
        blocks.push(
          new Paragraph({
            children: [new TextRun({ text: txt, color: DEFAULT_TEXT_COLOR })],
          }),
        )
      }
      continue
    }

    if (node.nodeType !== Node.ELEMENT_NODE) continue
    const el = node as HTMLElement
    const tag = el.tagName.toLowerCase()

    if (tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4') {
      const headingMap = {
        h1: HeadingLevel.HEADING_1,
        h2: HeadingLevel.HEADING_2,
        h3: HeadingLevel.HEADING_3,
        h4: HeadingLevel.HEADING_4,
      }
      const runs = await extractRuns(el)
      blocks.push(
        new Paragraph({
          heading: headingMap[tag],
          alignment: getAlignment(el),
          children: runs,
          spacing: { before: 200, after: 120 },
        }),
      )
    } else if (tag === 'p' || tag === 'div') {
      const runs = await extractRuns(el)
      blocks.push(
        new Paragraph({
          alignment: getAlignment(el),
          children: runs.length > 0 ? runs : [new TextRun('')],
          spacing: { before: 60, after: 100 },
        }),
      )
    } else if (tag === 'blockquote') {
      const runs = await extractRuns(el, { italic: true, color: '475569' })
      blocks.push(
        new Paragraph({
          children: runs,
          indent: { left: 480 },
          border: {
            left: { style: BorderStyle.SINGLE, size: 12, color: '3B82F6', space: 8 },
          },
          spacing: { before: 120, after: 120 },
        }),
      )
    } else if (tag === 'ul' || tag === 'ol') {
      const items = Array.from(el.children).filter((c) => c.tagName.toLowerCase() === 'li')
      let index = 1
      for (const li of items) {
        const runs = await extractRuns(li)
        const prefix = tag === 'ol' ? `${index}. ` : '• '
        blocks.push(
          new Paragraph({
            children: [
              new TextRun({ text: prefix, bold: tag === 'ol', color: DEFAULT_TEXT_COLOR }),
              ...runs,
            ],
            indent: { left: 420 },
            spacing: { before: 40, after: 60 },
          }),
        )
        index++
      }
    } else if (tag === 'table') {
      blocks.push(await convertTable(el))
    } else if (tag === 'hr') {
      blocks.push(
        new Paragraph({
          border: {
            bottom: { style: BorderStyle.SINGLE, size: 6, color: 'CBD5E1', space: 1 },
          },
          spacing: { before: 160, after: 160 },
        }),
      )
    } else {
      const nested = await convertBlockNodes(el)
      blocks.push(...nested)
    }
  }

  return blocks
}

export async function exportHtmlToDocxBlob(
  html: string,
  permissions?: ExportPermissions,
): Promise<Blob> {
  const parser = new DOMParser()
  const parsed = parser.parseFromString(html || '<p></p>', 'text/html')
  const children = await convertBlockNodes(parsed.body)

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: {
            color: DEFAULT_TEXT_COLOR,
            font: DEFAULT_FONT,
            size: 22,
          },
        },
        heading1: {
          run: {
            color: DEFAULT_TEXT_COLOR,
            font: DEFAULT_FONT,
            bold: true,
            size: 36,
          },
        },
        heading2: {
          run: {
            color: DEFAULT_TEXT_COLOR,
            font: DEFAULT_FONT,
            bold: true,
            size: 30,
          },
        },
        heading3: {
          run: {
            color: DEFAULT_TEXT_COLOR,
            font: DEFAULT_FONT,
            bold: true,
            size: 26,
          },
        },
        heading4: {
          run: {
            color: DEFAULT_TEXT_COLOR,
            font: DEFAULT_FONT,
            bold: true,
            size: 24,
          },
        },
      },
    },
    sections: [
      {
        properties: {
          page: {
            margin: {
              top: 1440,
              right: 1440,
              bottom: 1440,
              left: 1440,
            },
          },
        },
        children: children.length > 0 ? children : [new Paragraph('')],
      },
    ],
  })

  const rawBlob = await Packer.toBlob(doc)
  let buffer = await rawBlob.arrayBuffer()

  if (permissions?.writeMode === 'readonly') {
    buffer = await applyDocxReadOnlyProtection(buffer, permissions.writePassword.trim())
  }
  if (permissions?.readMode === 'password' && permissions.readPassword.trim()) {
    buffer = await encryptOoxmlAgile(buffer, permissions.readPassword.trim())
  }

  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  })
}

export function exportHtmlToStandaloneHtml(html: string, title: string): Blob {
  const full = `<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8" />
  <title>${title.replace(/</g, '&lt;')}</title>
  <style>
    body { max-width: 820px; margin: 40px auto; padding: 0 24px; font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif; line-height: 1.75; color: #1e293b; }
    table { border-collapse: collapse; width: 100%; margin: 16px 0; }
    td, th { border: 1px solid #cbd5e1; padding: 8px 10px; }
    th { background: #f1f5f9; }
    img { max-width: 100%; }
  </style>
</head>
<body>${html}</body>
</html>`
  return new Blob([full], { type: 'text/html;charset=utf-8' })
}
