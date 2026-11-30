import * as pdfjsLib from 'pdfjs-dist'
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url'
import { PDFDocument, degrees } from '@cantoo/pdf-lib'
import type { ExportPermissions, PdfAnnotation, PdfEditsData, PdfPageState } from '../types'
import { generateId } from '../storage/db'
import { generateRandomLockPassword } from './ooxmlCrypto'

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl

export { pdfjsLib }

export async function loadPdfDocument(buffer: ArrayBuffer): Promise<pdfjsLib.PDFDocumentProxy> {
  const loadingTask = pdfjsLib.getDocument({ data: buffer.slice(0) })
  return loadingTask.promise
}

export async function initPdfEdits(buffer: ArrayBuffer): Promise<PdfEditsData> {
  const pdf = await loadPdfDocument(buffer)
  const pages: PdfPageState[] = []
  for (let i = 0; i < pdf.numPages; i++) {
    pages.push({
      id: generateId('page'),
      originalPageIndex: i,
      rotation: 0,
      annotations: [],
    })
  }
  await pdf.destroy()
  return { pages }
}

function loadImage(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image()
    img.onload = () => resolve(img)
    img.onerror = reject
    img.src = src
  })
}

function wrapTextLines(
  ctx: CanvasRenderingContext2D,
  text: string,
  maxWidth: number,
): string[] {
  const paragraphs = text.split('\n')
  const lines: string[] = []
  for (const para of paragraphs) {
    if (!para) {
      lines.push('')
      continue
    }
    let current = ''
    for (const ch of para) {
      const test = current + ch
      if (maxWidth > 0 && ctx.measureText(test).width > maxWidth && current.length > 0) {
        lines.push(current)
        current = ch
      } else {
        current = test
      }
    }
    if (current) lines.push(current)
  }
  return lines
}

export async function renderAnnotationsToCanvas(
  ctx: CanvasRenderingContext2D,
  width: number,
  height: number,
  annotations: PdfAnnotation[],
): Promise<void> {
  const scaleFactor = width / 800

  for (const ann of annotations) {
    ctx.save()

    if (ann.type === 'whiteout') {
      ctx.fillStyle = ann.fillColor || '#FFFFFF'
      ctx.fillRect(ann.x * width, ann.y * height, ann.width * width, ann.height * height)
    } else if (ann.type === 'rect') {
      const rx = ann.x * width
      const ry = ann.y * height
      const rw = ann.width * width
      const rh = ann.height * height
      if (ann.fillColor && ann.fillColor !== 'transparent') {
        ctx.fillStyle = ann.fillColor
        ctx.fillRect(rx, ry, rw, rh)
      }
      ctx.strokeStyle = ann.strokeColor
      ctx.lineWidth = Math.max(1, ann.strokeWidth * scaleFactor)
      ctx.strokeRect(rx, ry, rw, rh)
    } else if (ann.type === 'pen' || ann.type === 'highlight') {
      if (ann.points.length > 1) {
        ctx.beginPath()
        ctx.strokeStyle = ann.color
        ctx.lineWidth = Math.max(1, ann.strokeWidth * scaleFactor)
        ctx.lineCap = 'round'
        ctx.lineJoin = 'round'
        if (ann.type === 'highlight') {
          ctx.globalAlpha = 0.35
        }
        ctx.moveTo(ann.points[0].x * width, ann.points[0].y * height)
        for (let i = 1; i < ann.points.length; i++) {
          ctx.lineTo(ann.points[i].x * width, ann.points[i].y * height)
        }
        ctx.stroke()
      }
    } else if (ann.type === 'image') {
      try {
        const img = await loadImage(ann.dataUrl)
        ctx.drawImage(img, ann.x * width, ann.y * height, ann.width * width, ann.height * height)
      } catch {
        // Ignore invalid image data
      }
    } else if (ann.type === 'text') {
      const tx = ann.x * width
      const ty = ann.y * height
      const tw = ann.width * width
      const th = ann.height * height

      if (ann.bgColor && ann.bgColor !== 'transparent') {
        ctx.fillStyle = ann.bgColor
        ctx.fillRect(tx, ty, tw, th)
      }

      const pxSize = Math.max(8, ann.fontSize * scaleFactor)
      ctx.font = `${ann.bold ? '700' : '400'} ${pxSize}px -apple-system, BlinkMacSystemFont, "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", sans-serif`
      ctx.fillStyle = ann.color || '#111827'
      ctx.textBaseline = 'top'

      const padding = 4 * scaleFactor
      const lineHeight = pxSize * 1.35
      const lines = wrapTextLines(ctx, ann.text || '', Math.max(20, tw - padding * 2))
      lines.forEach((line, idx) => {
        ctx.fillText(line, tx + padding, ty + padding + idx * lineHeight)
      })
    }

    ctx.restore()
  }
}

async function canvasToPngBytes(canvas: HTMLCanvasElement): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    canvas.toBlob(async (blob) => {
      if (!blob) {
        reject(new Error('Failed to render PDF overlay'))
        return
      }
      const buf = await blob.arrayBuffer()
      resolve(new Uint8Array(buf))
    }, 'image/png')
  })
}

export async function exportEditedPdfBlob(
  originalBuffer: ArrayBuffer,
  edits: PdfEditsData,
  permissions?: ExportPermissions,
): Promise<Blob> {
  const srcDoc = await PDFDocument.load(originalBuffer.slice(0), { ignoreEncryption: true })
  const outDoc = await PDFDocument.create()

  for (const pageState of edits.pages) {
    let copiedPage
    if (pageState.originalPageIndex < 0) {
      copiedPage = outDoc.addPage([595, 842])
    } else {
      const [copied] = await outDoc.copyPages(srcDoc, [pageState.originalPageIndex])
      copiedPage = copied
      outDoc.addPage(copiedPage)
    }

    const existingAngle = ((copiedPage.getRotation().angle % 360) + 360) % 360
    const totalAngle = (existingAngle + pageState.rotation) % 360
    copiedPage.setRotation(degrees(totalAngle))

    if (pageState.annotations.length > 0) {
      const { width: mediaW, height: mediaH } = copiedPage.getSize()
      const isSwapped = totalAngle === 90 || totalAngle === 270
      const visualW = isSwapped ? mediaH : mediaW
      const visualH = isSwapped ? mediaW : mediaH

      const dpr = 2.5
      const visualCanvas = document.createElement('canvas')
      visualCanvas.width = Math.max(1, Math.round(visualW * dpr))
      visualCanvas.height = Math.max(1, Math.round(visualH * dpr))
      const vCtx = visualCanvas.getContext('2d')!
      await renderAnnotationsToCanvas(
        vCtx,
        visualCanvas.width,
        visualCanvas.height,
        pageState.annotations,
      )

      // Align overlay with unrotated MediaBox coordinates
      const mediaCanvas = document.createElement('canvas')
      mediaCanvas.width = Math.max(1, Math.round(mediaW * dpr))
      mediaCanvas.height = Math.max(1, Math.round(mediaH * dpr))
      const mCtx = mediaCanvas.getContext('2d')!

      mCtx.save()
      if (totalAngle === 0) {
        mCtx.drawImage(visualCanvas, 0, 0, mediaCanvas.width, mediaCanvas.height)
      } else if (totalAngle === 90) {
        mCtx.translate(0, mediaCanvas.height)
        mCtx.rotate(-Math.PI / 2)
        mCtx.drawImage(visualCanvas, 0, 0, visualCanvas.width, visualCanvas.height)
      } else if (totalAngle === 180) {
        mCtx.translate(mediaCanvas.width, mediaCanvas.height)
        mCtx.rotate(Math.PI)
        mCtx.drawImage(visualCanvas, 0, 0, visualCanvas.width, visualCanvas.height)
      } else if (totalAngle === 270) {
        mCtx.translate(mediaCanvas.width, 0)
        mCtx.rotate(Math.PI / 2)
        mCtx.drawImage(visualCanvas, 0, 0, visualCanvas.width, visualCanvas.height)
      }
      mCtx.restore()

      const pngBytes = await canvasToPngBytes(mediaCanvas)
      const embeddedPng = await outDoc.embedPng(pngBytes)
      copiedPage.drawImage(embeddedPng, {
        x: 0,
        y: 0,
        width: mediaW,
        height: mediaH,
      })
    }
  }

  // Apply ISO 32000-2 AES-256 PDF Read & Write permissions if configured
  const needsProtection =
    permissions &&
    (permissions.readMode === 'password' || permissions.writeMode === 'readonly')

  if (needsProtection) {
    const isWritable = permissions.writeMode === 'writable'
    const readPwd = permissions.readMode === 'password' ? permissions.readPassword.trim() : ''
    const writePwd = permissions.writePassword.trim()
    const ownerPassword =
      writePwd ||
      (permissions.readMode === 'password' && isWritable
        ? readPwd
        : generateRandomLockPassword())

    outDoc.encrypt({
      userPassword: readPwd,
      ownerPassword,
      algorithm: 'AES-256',
      permissions: {
        modifying: isWritable,
        annotating: isWritable,
        fillingForms: isWritable,
        documentAssembly: isWritable,
        copying: permissions.allowCopy,
        printing: permissions.allowPrint ? 'highResolution' : false,
        contentAccessibility: true,
      },
    })
  }

  const savedBytes = await outDoc.save()
  const arrayBuf = savedBytes.buffer.slice(
    savedBytes.byteOffset,
    savedBytes.byteOffset + savedBytes.byteLength,
  ) as ArrayBuffer
  return new Blob([arrayBuf], { type: 'application/pdf' })
}
