import { PDFDocument } from '@cantoo/pdf-lib'
import type { ExcelWorkbookData, StoredDocument } from '../types'
import { generateId } from '../storage/db'
import { initPdfEdits } from './pdfUtils'
import { exportHtmlToDocxBlob } from './wordUtils'
import { exportExcelToXlsxBlob } from './excelUtils'

export async function createBlankPdfDocument(name = '未命名文档.pdf'): Promise<StoredDocument> {
  const pdfDoc = await PDFDocument.create()
  // Standard A4 size (595 x 842 pt)
  pdfDoc.addPage([595, 842])
  const bytes = await pdfDoc.save()
  const arrayBuffer = bytes.buffer.slice(
    bytes.byteOffset,
    bytes.byteOffset + bytes.byteLength,
  ) as ArrayBuffer
  const pdfEdits = await initPdfEdits(arrayBuffer)
  const now = Date.now()
  return {
    id: generateId('doc'),
    name,
    type: 'pdf',
    createdAt: now,
    updatedAt: now,
    size: arrayBuffer.byteLength,
    originalFile: arrayBuffer,
    pdfEdits,
  }
}

export function createBlankWordDocument(name = '未命名文档.docx'): StoredDocument {
  const now = Date.now()
  const html = `<h1>未命名文档</h1><p>在此开始编辑您的 Word 文档，支持标题、加粗、颜色、列表、表格与图片插入，完成后可一键导出为 <strong>.docx</strong> 文件。</p>`
  return {
    id: generateId('doc'),
    name,
    type: 'word',
    createdAt: now,
    updatedAt: now,
    size: html.length,
    wordHtml: html,
  }
}

export function createBlankExcelDocument(name = '未命名表格.xlsx'): StoredDocument {
  const now = Date.now()
  const excelData: ExcelWorkbookData = {
    activeSheetIndex: 0,
    sheets: [
      {
        id: generateId('sheet'),
        name: 'Sheet1',
        rows: 40,
        cols: 16,
        colWidths: { 0: 140, 1: 120, 2: 120, 3: 140 },
        cells: {},
      },
    ],
  }
  return {
    id: generateId('doc'),
    name,
    type: 'excel',
    createdAt: now,
    updatedAt: now,
    size: 1024,
    excelData,
  }
}

export async function createSampleWordDocument(): Promise<StoredDocument> {
  const html = `
    <h1>2026 年度项目季度汇报（示例）</h1>
    <p><strong>汇报人：</strong>产品研发部 &nbsp;&nbsp;|&nbsp;&nbsp; <strong>日期：</strong>2026 年第四季度</p>
    <h2>一、核心进展概览</h2>
    <p>本季度团队围绕在线办公协作工具完成了核心功能迭代，涵盖 <strong>Word 富文本编辑</strong>、<strong>Excel 在线公式表格</strong> 以及 <strong>PDF 标注签章与页面管理</strong> 等模块。</p>
    <ul>
      <li>支持浏览器本地解析与导出，无需额外服务器，保障文档数据安全；</li>
      <li>支持 IndexedDB 本地自动保存，刷新页面不丢失编辑进度；</li>
      <li>一键导出标准 <code>.docx</code>、<code>.xlsx</code> 与 <code>.pdf</code> 文件。</li>
    </ul>
    <h2>二、里程碑进度表</h2>
    <table>
      <tbody>
        <tr>
          <th>模块名称</th>
          <th>负责人</th>
          <th>当前状态</th>
          <th>备注</th>
        </tr>
        <tr>
          <td>Word 在线编辑器</td>
          <td>林默</td>
          <td>已完成</td>
          <td>支持表格、样式、图片与导出</td>
        </tr>
        <tr>
          <td>Excel 电子表格</td>
          <td>陈晨</td>
          <td>已完成</td>
          <td>支持 SUM/AVERAGE 公式计算</td>
        </tr>
        <tr>
          <td>PDF 标注与签章</td>
          <td>周远</td>
          <td>已完成</td>
          <td>支持涂白改字、中文批注、页面旋转重排</td>
        </tr>
      </tbody>
    </table>
    <blockquote>提示：您可以直接修改上方文字或表格，然后点击右上角「导出 .docx」验证效果。</blockquote>
  `
  const blob = await exportHtmlToDocxBlob(html)
  const buf = await blob.arrayBuffer()
  const now = Date.now()
  return {
    id: generateId('doc'),
    name: '季度项目汇报示例.docx',
    type: 'word',
    createdAt: now,
    updatedAt: now,
    size: buf.byteLength,
    originalFile: buf,
    wordHtml: html,
  }
}

export async function createSampleExcelDocument(): Promise<StoredDocument> {
  const excelData: ExcelWorkbookData = {
    activeSheetIndex: 0,
    sheets: [
      {
        id: generateId('sheet'),
        name: '费用预算表',
        rows: 40,
        cols: 16,
        colWidths: { 0: 160, 1: 110, 2: 110, 3: 110, 4: 130, 5: 180 },
        cells: {
          '0:0': { value: '费用项目', style: { bold: true, bgColor: '#E2E8F0', align: 'center' } },
          '0:1': { value: '单价 (元)', style: { bold: true, bgColor: '#E2E8F0', align: 'center' } },
          '0:2': { value: '数量', style: { bold: true, bgColor: '#E2E8F0', align: 'center' } },
          '0:3': { value: '折扣', style: { bold: true, bgColor: '#E2E8F0', align: 'center' } },
          '0:4': { value: '小计 (公式)', style: { bold: true, bgColor: '#DBEAFE', align: 'center', color: '#1D4ED8' } },
          '0:5': { value: '说明', style: { bold: true, bgColor: '#E2E8F0', align: 'center' } },

          '1:0': { value: '云服务器资源' },
          '1:1': { value: '1200', style: { align: 'right' } },
          '1:2': { value: '6', style: { align: 'right' } },
          '1:3': { value: '0.9', style: { align: 'right' } },
          '1:4': { value: '=B2*C2*D2', style: { align: 'right', bold: true } },
          '1:5': { value: '半年包年包月折扣' },

          '2:0': { value: '前端监控服务' },
          '2:1': { value: '480', style: { align: 'right' } },
          '2:2': { value: '12', style: { align: 'right' } },
          '2:3': { value: '1', style: { align: 'right' } },
          '2:4': { value: '=B3*C3*D3', style: { align: 'right', bold: true } },
          '2:5': { value: '按月计费' },

          '3:0': { value: '域名与 SSL 证书' },
          '3:1': { value: '350', style: { align: 'right' } },
          '3:2': { value: '4', style: { align: 'right' } },
          '3:3': { value: '1', style: { align: 'right' } },
          '3:4': { value: '=B4*C4*D4', style: { align: 'right', bold: true } },
          '3:5': { value: '年度续费' },

          '4:0': { value: '设计素材与字体授权' },
          '4:1': { value: '899', style: { align: 'right' } },
          '4:2': { value: '2', style: { align: 'right' } },
          '4:3': { value: '0.85', style: { align: 'right' } },
          '4:4': { value: '=B5*C5*D5', style: { align: 'right', bold: true } },
          '4:5': { value: '团队商用授权' },

          '5:0': { value: '合计金额', style: { bold: true, bgColor: '#FEF3C7' } },
          '5:1': { value: '', style: { bgColor: '#FEF3C7' } },
          '5:2': { value: '=SUM(C2:C5)', style: { bold: true, bgColor: '#FEF3C7', align: 'right' } },
          '5:3': { value: '均值:', style: { bgColor: '#FEF3C7', align: 'right' } },
          '5:4': { value: '=SUM(E2:E5)', style: { bold: true, bgColor: '#FEF3C7', align: 'right', color: '#B45309' } },
          '5:5': { value: '双击任意单元格即可修改数值或公式', style: { bgColor: '#FEF3C7', color: '#92400E' } },
        },
      },
      {
        id: generateId('sheet'),
        name: '团队成员',
        rows: 40,
        cols: 16,
        colWidths: { 0: 120, 1: 140, 2: 180 },
        cells: {
          '0:0': { value: '姓名', style: { bold: true, bgColor: '#E2E8F0' } },
          '0:1': { value: '岗位', style: { bold: true, bgColor: '#E2E8F0' } },
          '0:2': { value: '负责方向', style: { bold: true, bgColor: '#E2E8F0' } },
          '1:0': { value: '林默' },
          '1:1': { value: '高级前端工程师' },
          '1:2': { value: '富文本与文档架构' },
          '2:0': { value: '陈晨' },
          '2:1': { value: '前端工程师' },
          '2:2': { value: '电子表格与公式引擎' },
        },
      },
    ],
  }
  const blob = await exportExcelToXlsxBlob(excelData)
  const buf = await blob.arrayBuffer()
  const now = Date.now()
  return {
    id: generateId('doc'),
    name: '季度预算表_示例.xlsx',
    type: 'excel',
    createdAt: now,
    updatedAt: now,
    size: buf.byteLength,
    originalFile: buf,
    excelData,
  }
}

async function createSamplePdfPageImage(pageNumber: number): Promise<Uint8Array> {
  const canvas = document.createElement('canvas')
  canvas.width = 1190
  canvas.height = 1684
  const ctx = canvas.getContext('2d')!

  ctx.fillStyle = '#FFFFFF'
  ctx.fillRect(0, 0, canvas.width, canvas.height)

  // Header accent bar
  ctx.fillStyle = '#1E3A8A'
  ctx.fillRect(80, 90, 1030, 12)

  ctx.fillStyle = '#0F172A'
  ctx.font = 'bold 46px -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif'
  if (pageNumber === 1) {
    ctx.fillText('项目合作确认函（示例 PDF）', 80, 180)
    ctx.fillStyle = '#64748B'
    ctx.font = '24px -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif'
    ctx.fillText('文档编号：DOC-2026-0088     |     第 1 页 / 共 2 页', 80, 232)

    ctx.strokeStyle = '#E2E8F0'
    ctx.lineWidth = 2
    ctx.beginPath()
    ctx.moveTo(80, 268)
    ctx.lineTo(1110, 268)
    ctx.stroke()

    ctx.fillStyle = '#1E293B'
    ctx.font = '28px -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif'
    const lines = [
      '甲方（委托方）：星辰科技有限公司',
      '乙方（服务方）：极光数字工作室',
      '',
      '一、合作内容',
      '双方就「在线文档编辑平台」的界面设计与前端研发达成一致，',
      '交付范围包含 PDF 标注签章、Word 富文本编辑与 Excel 表格编辑模块。',
      '',
      '二、体验指引（您可以直接在本页进行编辑测试）',
      '1. 使用顶部「涂白」工具遮盖下方待修改金额，再用「文字」工具填新值；',
      '2. 使用「荧光笔」或「画笔」标注重点条款；',
      '3. 使用「签名/印章」工具在下方签署区域添加手写签名；',
      '4. 在左侧页面栏旋转、调整页面顺序或删除页面，最后点击「导出 .pdf」。',
    ]
    lines.forEach((line, idx) => {
      ctx.fillText(line, 80, 340 + idx * 54)
    })

    // Highlight box
    ctx.fillStyle = '#F8FAFC'
    ctx.strokeStyle = '#CBD5E1'
    ctx.lineWidth = 2
    ctx.fillRect(80, 1030, 1030, 140)
    ctx.strokeRect(80, 1030, 1030, 140)

    ctx.fillStyle = '#0F172A'
    ctx.font = 'bold 30px -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif'
    ctx.fillText('合同暂定总额：¥ 88,000.00 元（可使用涂白+文字修改）', 120, 1112)

    // Signature area
    ctx.fillStyle = '#334155'
    ctx.font = '28px -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif'
    ctx.fillText('甲方签字 / 盖章：____________________', 80, 1340)
    ctx.fillText('乙方签字 / 盖章：____________________', 620, 1340)
    ctx.fillText('签署日期：2026 年 ____ 月 ____ 日', 80, 1430)
  } else {
    ctx.fillText('附件：交付验收清单（第 2 页）', 80, 180)
    ctx.fillStyle = '#64748B'
    ctx.font = '24px -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif'
    ctx.fillText('文档编号：DOC-2026-0088     |     第 2 页 / 共 2 页', 80, 232)

    ctx.fillStyle = '#1E293B'
    ctx.font = '28px -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif'
    const items = [
      '☐ 1. 支持上传 .pdf / .docx / .xlsx / .xls / .csv 文件',
      '☐ 2. 支持在线文字编辑、表格公式与 PDF 标注涂白',
      '☐ 3. 支持浏览器 IndexedDB 自动保存草稿',
      '☐ 4. 支持一键导出标准原格式文件并可正常重新打开',
      '',
      '您可以在左侧缩略图面板测试旋转本页、调整页序或删除本页。',
    ]
    items.forEach((line, idx) => {
      ctx.fillText(line, 80, 360 + idx * 66)
    })
  }

  return new Promise((resolve, reject) => {
    canvas.toBlob(async (blob) => {
      if (!blob) return reject(new Error('Failed to generate sample PDF page'))
      const buf = await blob.arrayBuffer()
      resolve(new Uint8Array(buf))
    }, 'image/png')
  })
}

export async function createSamplePdfDocument(): Promise<StoredDocument> {
  const pdfDoc = await PDFDocument.create()
  for (const p of [1, 2]) {
    const pngBytes = await createSamplePdfPageImage(p)
    const img = await pdfDoc.embedPng(pngBytes)
    const page = pdfDoc.addPage([595, 842])
    page.drawImage(img, { x: 0, y: 0, width: 595, height: 842 })
  }
  const bytes = await pdfDoc.save()
  const arrayBuffer = bytes.buffer.slice(
    bytes.byteOffset,
    bytes.byteOffset + bytes.byteLength,
  ) as ArrayBuffer
  const pdfEdits = await initPdfEdits(arrayBuffer)
  const now = Date.now()
  return {
    id: generateId('doc'),
    name: '项目合作确认函_示例.pdf',
    type: 'pdf',
    createdAt: now,
    updatedAt: now,
    size: arrayBuffer.byteLength,
    originalFile: arrayBuffer,
    pdfEdits,
  }
}
