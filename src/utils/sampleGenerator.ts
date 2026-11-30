import { PDFDocument } from '@cantoo/pdf-lib'
import {
  BorderStyleTypes,
  CellValueType,
  HorizontalAlign,
  LocaleType,
  VerticalAlign,
  type IWorkbookData,
} from '@univerjs/presets'
import type { StoredDocument } from '../types'
import { generateId } from '../storage/db'
import { initPdfEdits } from './pdfUtils'
import { exportHtmlToDocxBlob } from './wordUtils'
import { createEmptyUniverWorkbook, exportUniverToXlsxBlob } from './excelUtils'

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
  return {
    id: generateId('doc'),
    name,
    type: 'excel',
    createdAt: now,
    updatedAt: now,
    size: 1024,
    univerWorkbook: createEmptyUniverWorkbook(name),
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
  const sheet1Id = generateId('sheet')
  const sheet2Id = generateId('sheet')
  const thinBorder = {
    t: { s: BorderStyleTypes.THIN, cl: { rgb: '#CBD5E1' } },
    b: { s: BorderStyleTypes.THIN, cl: { rgb: '#CBD5E1' } },
    l: { s: BorderStyleTypes.THIN, cl: { rgb: '#CBD5E1' } },
    r: { s: BorderStyleTypes.THIN, cl: { rgb: '#CBD5E1' } },
  }
  const headerStyle = {
    bl: 1,
    fs: 11,
    bg: { rgb: '#E2E8F0' },
    cl: { rgb: '#0F172A' },
    ht: HorizontalAlign.CENTER,
    vt: VerticalAlign.MIDDLE,
    bd: thinBorder,
  }
  const numStyle = {
    ht: HorizontalAlign.RIGHT,
    vt: VerticalAlign.MIDDLE,
    bd: thinBorder,
  }
  const currencyStyle = {
    ...numStyle,
    n: { pattern: '¥#,##0.00' },
  }
  const textCellStyle = {
    vt: VerticalAlign.MIDDLE,
    bd: thinBorder,
  }
  const summaryStyle = {
    bl: 1,
    bg: { rgb: '#FEF3C7' },
    cl: { rgb: '#92400E' },
    vt: VerticalAlign.MIDDLE,
    bd: thinBorder,
  }

  const univerWorkbook: Partial<IWorkbookData> = {
    id: generateId('wb'),
    name: '季度预算表_示例.xlsx',
    appVersion: '3.0.0-alpha',
    locale: LocaleType.ZH_CN,
    styles: {},
    sheetOrder: [sheet1Id, sheet2Id],
    sheets: {
      [sheet1Id]: {
        id: sheet1Id,
        name: '费用预算表',
        rowCount: 100,
        columnCount: 26,
        defaultColumnWidth: 110,
        defaultRowHeight: 28,
        freeze: { xSplit: 0, ySplit: 2, startRow: 2, startColumn: 0 },
        mergeData: [{ startRow: 0, startColumn: 0, endRow: 0, endColumn: 6 }],
        columnData: {
          0: { w: 180 },
          1: { w: 120 },
          2: { w: 90 },
          3: { w: 90 },
          4: { w: 140 },
          5: { w: 110 },
          6: { w: 220 },
        },
        rowData: {
          0: { h: 40 },
          1: { h: 32 },
        },
        cellData: {
          0: {
            0: {
              v: '2026 年度 Q4 项目研发费用预算表（支持公式 / 合并单元格 / 冻结表头 / 筛选排序 / 条件格式）',
              t: CellValueType.STRING,
              s: {
                bl: 1,
                fs: 13,
                bg: { rgb: '#1E3A8A' },
                cl: { rgb: '#FFFFFF' },
                ht: HorizontalAlign.CENTER,
                vt: VerticalAlign.MIDDLE,
              },
            },
          },
          1: {
            0: { v: '费用项目', t: CellValueType.STRING, s: headerStyle },
            1: { v: '单价 (元)', t: CellValueType.STRING, s: headerStyle },
            2: { v: '数量', t: CellValueType.STRING, s: headerStyle },
            3: { v: '折扣', t: CellValueType.STRING, s: headerStyle },
            4: {
              v: '小计 (公式)',
              t: CellValueType.STRING,
              s: { ...headerStyle, bg: { rgb: '#DBEAFE' }, cl: { rgb: '#1D4ED8' } },
            },
            5: { v: '预算级别', t: CellValueType.STRING, s: headerStyle },
            6: { v: '说明', t: CellValueType.STRING, s: headerStyle },
          },
          2: {
            0: { v: '云服务器集群资源', t: CellValueType.STRING, s: textCellStyle },
            1: { v: 1200, t: CellValueType.NUMBER, s: currencyStyle },
            2: { v: 6, t: CellValueType.NUMBER, s: numStyle },
            3: { v: 0.9, t: CellValueType.NUMBER, s: { ...numStyle, n: { pattern: '0%' } } },
            4: { f: '=B3*C3*D3', s: { ...currencyStyle, bl: 1 } },
            5: { f: '=IF(E3>=5000,"重点审批","常规")', s: { ...textCellStyle, ht: HorizontalAlign.CENTER } },
            6: { v: '半年包年包月折扣', t: CellValueType.STRING, s: textCellStyle },
          },
          3: {
            0: { v: '前端监控与日志服务', t: CellValueType.STRING, s: textCellStyle },
            1: { v: 480, t: CellValueType.NUMBER, s: currencyStyle },
            2: { v: 12, t: CellValueType.NUMBER, s: numStyle },
            3: { v: 1, t: CellValueType.NUMBER, s: { ...numStyle, n: { pattern: '0%' } } },
            4: { f: '=B4*C4*D4', s: { ...currencyStyle, bl: 1 } },
            5: { f: '=IF(E4>=5000,"重点审批","常规")', s: { ...textCellStyle, ht: HorizontalAlign.CENTER } },
            6: { v: '按月计费', t: CellValueType.STRING, s: textCellStyle },
          },
          4: {
            0: { v: '域名与 SSL 证书', t: CellValueType.STRING, s: textCellStyle },
            1: { v: 350, t: CellValueType.NUMBER, s: currencyStyle },
            2: { v: 4, t: CellValueType.NUMBER, s: numStyle },
            3: { v: 1, t: CellValueType.NUMBER, s: { ...numStyle, n: { pattern: '0%' } } },
            4: { f: '=B5*C5*D5', s: { ...currencyStyle, bl: 1 } },
            5: { f: '=IF(E5>=5000,"重点审批","常规")', s: { ...textCellStyle, ht: HorizontalAlign.CENTER } },
            6: { v: '年度续费', t: CellValueType.STRING, s: textCellStyle },
          },
          5: {
            0: { v: '设计素材与字体授权', t: CellValueType.STRING, s: textCellStyle },
            1: { v: 899, t: CellValueType.NUMBER, s: currencyStyle },
            2: { v: 2, t: CellValueType.NUMBER, s: numStyle },
            3: { v: 0.85, t: CellValueType.NUMBER, s: { ...numStyle, n: { pattern: '0%' } } },
            4: { f: '=B6*C6*D6', s: { ...currencyStyle, bl: 1 } },
            5: { f: '=IF(E6>=5000,"重点审批","常规")', s: { ...textCellStyle, ht: HorizontalAlign.CENTER } },
            6: { v: '团队商用授权', t: CellValueType.STRING, s: textCellStyle },
          },
          6: {
            0: { v: '合计金额', t: CellValueType.STRING, s: summaryStyle },
            1: { v: '', s: summaryStyle },
            2: { f: '=SUM(C3:C6)', s: { ...summaryStyle, ht: HorizontalAlign.RIGHT } },
            3: { v: '均值:', t: CellValueType.STRING, s: { ...summaryStyle, ht: HorizontalAlign.RIGHT } },
            4: {
              f: '=SUM(E3:E6)',
              s: { ...summaryStyle, ht: HorizontalAlign.RIGHT, n: { pattern: '¥#,##0.00' } },
            },
            5: {
              f: '=AVERAGE(E3:E6)',
              s: { ...summaryStyle, ht: HorizontalAlign.RIGHT, n: { pattern: '¥#,##0.00' } },
            },
            6: {
              v: '支持 400+ Excel 公式、拖拽填充、筛选排序与条件格式',
              t: CellValueType.STRING,
              s: summaryStyle,
            },
          },
        },
      },
      [sheet2Id]: {
        id: sheet2Id,
        name: '团队成员',
        rowCount: 100,
        columnCount: 26,
        defaultColumnWidth: 120,
        defaultRowHeight: 28,
        columnData: { 0: { w: 120 }, 1: { w: 160 }, 2: { w: 220 } },
        cellData: {
          0: {
            0: { v: '姓名', t: CellValueType.STRING, s: headerStyle },
            1: { v: '岗位', t: CellValueType.STRING, s: headerStyle },
            2: { v: '负责方向', t: CellValueType.STRING, s: headerStyle },
          },
          1: {
            0: { v: '林默', t: CellValueType.STRING, s: textCellStyle },
            1: { v: '高级前端工程师', t: CellValueType.STRING, s: textCellStyle },
            2: { v: '富文本与文档架构', t: CellValueType.STRING, s: textCellStyle },
          },
          2: {
            0: { v: '陈晨', t: CellValueType.STRING, s: textCellStyle },
            1: { v: '前端工程师', t: CellValueType.STRING, s: textCellStyle },
            2: { v: 'Canvas 电子表格与公式引擎', t: CellValueType.STRING, s: textCellStyle },
          },
          3: {
            0: { v: '周远', t: CellValueType.STRING, s: textCellStyle },
            1: { v: '图形引擎工程师', t: CellValueType.STRING, s: textCellStyle },
            2: { v: 'PDF 标注签章与权限加密', t: CellValueType.STRING, s: textCellStyle },
          },
        },
      },
    },
  }

  const blob = await exportUniverToXlsxBlob(univerWorkbook)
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
    univerWorkbook,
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
