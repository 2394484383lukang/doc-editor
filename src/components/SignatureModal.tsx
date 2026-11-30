import React, { useEffect, useRef, useState } from 'react'
import { Eraser, ImagePlus, PenLine, X } from 'lucide-react'

interface SignatureModalProps {
  onConfirm: (dataUrl: string, aspectRatio: number) => void
  onClose: () => void
}

const INK_COLORS = [
  { label: '黑色', value: '#0F172A' },
  { label: '蓝墨', value: '#1D4ED8' },
  { label: '印章红', value: '#DC2626' },
]

export const SignatureModal: React.FC<SignatureModalProps> = ({ onConfirm, onClose }) => {
  const [tab, setTab] = useState<'draw' | 'upload'>('draw')
  const [inkColor, setInkColor] = useState('#0F172A')
  const [hasStroke, setHasStroke] = useState(false)
  const canvasRef = useRef<HTMLCanvasElement>(null)
  const drawingRef = useRef(false)
  const lastPtRef = useRef<{ x: number; y: number } | null>(null)

  useEffect(() => {
    const canvas = canvasRef.current
    if (!canvas) return
    const ctx = canvas.getContext('2d')
    if (ctx) {
      ctx.lineCap = 'round'
      ctx.lineJoin = 'round'
    }
  }, [tab])

  const getPos = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const canvas = canvasRef.current!
    const rect = canvas.getBoundingClientRect()
    return {
      x: ((e.clientX - rect.left) / rect.width) * canvas.width,
      y: ((e.clientY - rect.top) / rect.height) * canvas.height,
    }
  }

  const handlePointerDown = (e: React.PointerEvent<HTMLCanvasElement>) => {
    e.currentTarget.setPointerCapture(e.pointerId)
    drawingRef.current = true
    lastPtRef.current = getPos(e)
    setHasStroke(true)
  }

  const handlePointerMove = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (!drawingRef.current || !lastPtRef.current) return
    const canvas = canvasRef.current!
    const ctx = canvas.getContext('2d')!
    const pt = getPos(e)
    ctx.strokeStyle = inkColor
    ctx.lineWidth = 4
    ctx.lineCap = 'round'
    ctx.lineJoin = 'round'
    ctx.beginPath()
    ctx.moveTo(lastPtRef.current.x, lastPtRef.current.y)
    ctx.lineTo(pt.x, pt.y)
    ctx.stroke()
    lastPtRef.current = pt
  }

  const handlePointerUp = () => {
    drawingRef.current = false
    lastPtRef.current = null
  }

  const handleClear = () => {
    const canvas = canvasRef.current
    if (!canvas) return
    const ctx = canvas.getContext('2d')!
    ctx.clearRect(0, 0, canvas.width, canvas.height)
    setHasStroke(false)
  }

  const handleSaveSignature = () => {
    const canvas = canvasRef.current
    if (!canvas || !hasStroke) return
    const ctx = canvas.getContext('2d')!
    const { width, height } = canvas
    const imgData = ctx.getImageData(0, 0, width, height).data

    let minX = width
    let minY = height
    let maxX = 0
    let maxY = 0
    for (let y = 0; y < height; y++) {
      for (let x = 0; x < width; x++) {
        if (imgData[(y * width + x) * 4 + 3] > 0) {
          if (x < minX) minX = x
          if (x > maxX) maxX = x
          if (y < minY) minY = y
          if (y > maxY) maxY = y
        }
      }
    }

    if (maxX <= minX || maxY <= minY) return
    const pad = 12
    const cx = Math.max(0, minX - pad)
    const cy = Math.max(0, minY - pad)
    const cw = Math.min(width - cx, maxX - minX + pad * 2)
    const ch = Math.min(height - cy, maxY - minY + pad * 2)

    const out = document.createElement('canvas')
    out.width = cw
    out.height = ch
    out.getContext('2d')!.drawImage(canvas, cx, cy, cw, ch, 0, 0, cw, ch)
    onConfirm(out.toDataURL('image/png'), cw / ch)
  }

  const handleImageUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0]
    if (!file) return
    const reader = new FileReader()
    reader.onload = () => {
      if (typeof reader.result !== 'string') return
      const dataUrl = reader.result
      const img = new Image()
      img.onload = () => {
        onConfirm(dataUrl, (img.naturalWidth || 200) / (img.naturalHeight || 100))
      }
      img.src = dataUrl
    }
    reader.readAsDataURL(file)
  }

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4">
      <div className="bg-white rounded-xl shadow-2xl border border-slate-200 w-full max-w-lg overflow-hidden">
        <div className="flex items-center justify-between px-5 py-3.5 border-b border-slate-200">
          <h3 className="text-base font-semibold text-slate-800">插入签名或图片印章</h3>
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded-md text-slate-400 hover:text-slate-700 hover:bg-slate-100"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="px-5 pt-4 flex gap-2 border-b border-slate-100">
          <button
            type="button"
            onClick={() => setTab('draw')}
            className={`px-3 py-2 text-sm font-medium border-b-2 transition-colors flex items-center gap-1.5 ${
              tab === 'draw'
                ? 'border-rose-600 text-rose-600'
                : 'border-transparent text-slate-500 hover:text-slate-700'
            }`}
          >
            <PenLine className="w-4 h-4" />
            手写签名
          </button>
          <button
            type="button"
            onClick={() => setTab('upload')}
            className={`px-3 py-2 text-sm font-medium border-b-2 transition-colors flex items-center gap-1.5 ${
              tab === 'upload'
                ? 'border-rose-600 text-rose-600'
                : 'border-transparent text-slate-500 hover:text-slate-700'
            }`}
          >
            <ImagePlus className="w-4 h-4" />
            上传印章 / 图片
          </button>
        </div>

        <div className="p-5">
          {tab === 'draw' ? (
            <div>
              <div className="flex items-center justify-between mb-3">
                <div className="flex items-center gap-2 text-xs text-slate-600">
                  <span>笔迹颜色：</span>
                  {INK_COLORS.map((c) => (
                    <button
                      key={c.value}
                      type="button"
                      onClick={() => setInkColor(c.value)}
                      className={`px-2 py-1 rounded-md border flex items-center gap-1.5 ${
                        inkColor === c.value
                          ? 'border-rose-500 bg-rose-50 text-rose-700 font-medium'
                          : 'border-slate-200 text-slate-600 hover:bg-slate-50'
                      }`}
                    >
                      <span
                        className="w-3 h-3 rounded-full"
                        style={{ backgroundColor: c.value }}
                      />
                      {c.label}
                    </button>
                  ))}
                </div>
                <button
                  type="button"
                  onClick={handleClear}
                  className="text-xs text-slate-500 hover:text-slate-800 flex items-center gap-1 px-2 py-1 rounded hover:bg-slate-100"
                >
                  <Eraser className="w-3.5 h-3.5" />
                  清空
                </button>
              </div>

              <div className="border-2 border-dashed border-slate-300 rounded-lg bg-slate-50 relative overflow-hidden">
                <canvas
                  ref={canvasRef}
                  width={560}
                  height={220}
                  onPointerDown={handlePointerDown}
                  onPointerMove={handlePointerMove}
                  onPointerUp={handlePointerUp}
                  onPointerLeave={handlePointerUp}
                  className="w-full h-[200px] cursor-crosshair touch-none"
                />
                {!hasStroke && (
                  <div className="pointer-events-none absolute inset-0 flex items-center justify-center text-slate-400 text-sm">
                    请在此区域用鼠标或触控板书写签名
                  </div>
                )}
              </div>

              <div className="mt-4 flex justify-end gap-2">
                <button
                  type="button"
                  onClick={onClose}
                  className="px-4 py-2 text-sm rounded-lg border border-slate-200 text-slate-600 hover:bg-slate-50"
                >
                  取消
                </button>
                <button
                  type="button"
                  disabled={!hasStroke}
                  onClick={handleSaveSignature}
                  className="px-4 py-2 text-sm rounded-lg bg-rose-600 text-white font-medium hover:bg-rose-700 disabled:opacity-40"
                >
                  插入到当前页
                </button>
              </div>
            </div>
          ) : (
            <label className="flex flex-col items-center justify-center h-48 border-2 border-dashed border-slate-300 rounded-xl bg-slate-50 hover:border-rose-400 hover:bg-rose-50/30 cursor-pointer transition-colors">
              <ImagePlus className="w-10 h-10 text-slate-400 mb-2" />
              <span className="text-sm font-medium text-slate-700">点击选择透明印章或图片文件</span>
              <span className="text-xs text-slate-400 mt-1">支持 PNG（推荐透明背景）、JPG、WebP</span>
              <input
                type="file"
                accept="image/*"
                className="hidden"
                onChange={handleImageUpload}
              />
            </label>
          )}
        </div>
      </div>
    </div>
  )
}
