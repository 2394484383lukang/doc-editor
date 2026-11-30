import React, { useState } from 'react'
import {
  Download,
  Eye,
  EyeOff,
  FileSpreadsheet,
  FileText,
  FileType2,
  Lock,
  LockOpen,
  Shield,
  ShieldCheck,
  X,
} from 'lucide-react'
import {
  DEFAULT_EXPORT_PERMISSIONS,
  type DocType,
  type ExportPermissions,
} from '../types'
import { ensureExtension } from '../utils/download'

interface ExportPermissionModalProps {
  docName: string
  docType: DocType
  exporting: boolean
  onConfirm: (permissions: ExportPermissions) => void
  onClose: () => void
}

export const ExportPermissionModal: React.FC<ExportPermissionModalProps> = ({
  docName,
  docType,
  exporting,
  onConfirm,
  onClose,
}) => {
  const [perms, setPerms] = useState<ExportPermissions>({ ...DEFAULT_EXPORT_PERMISSIONS })
  const [showReadPwd, setShowReadPwd] = useState(false)
  const [showWritePwd, setShowWritePwd] = useState(false)
  const [error, setError] = useState<string | null>(null)

  const ext = docType === 'pdf' ? '.pdf' : docType === 'word' ? '.docx' : '.xlsx'
  const finalFilename = ensureExtension(docName, ext)

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault()
    if (perms.readMode === 'password' && !perms.readPassword.trim()) {
      setError('已启用加密读取，请设置「打开密码」')
      return
    }
    setError(null)
    onConfirm(perms)
  }

  const accentBg =
    docType === 'pdf'
      ? 'bg-rose-600 hover:bg-rose-700'
      : docType === 'word'
      ? 'bg-blue-600 hover:bg-blue-700'
      : 'bg-emerald-600 hover:bg-emerald-700'

  const isProtected = perms.readMode === 'password' || perms.writeMode === 'readonly'

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4">
      <form
        onSubmit={handleSubmit}
        className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-lg overflow-hidden"
      >
        {/* Header */}
        <div className="flex items-center justify-between px-5 py-4 border-b border-slate-200">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-8 h-8 rounded-lg bg-slate-100 flex items-center justify-center text-slate-700 shrink-0">
              {docType === 'pdf' ? (
                <FileType2 className="w-4 h-4 text-rose-600" />
              ) : docType === 'word' ? (
                <FileText className="w-4 h-4 text-blue-600" />
              ) : (
                <FileSpreadsheet className="w-4 h-4 text-emerald-600" />
              )}
            </div>
            <div className="min-w-0">
              <h3 className="text-sm font-semibold text-slate-900">导出与读写权限设置</h3>
              <p className="text-xs text-slate-400 truncate">{finalFilename}</p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            disabled={exporting}
            className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="p-5 space-y-5 max-h-[75vh] overflow-y-auto">
          {/* Read Permission */}
          <div>
            <label className="text-xs font-semibold text-slate-700 flex items-center gap-1.5 mb-2">
              <Eye className="w-3.5 h-3.5 text-slate-500" />
              读权限（查看 / 打开权限）
            </label>
            <div className="grid grid-cols-2 gap-2.5">
              <button
                type="button"
                onClick={() => {
                  setPerms((p) => ({ ...p, readMode: 'public' }))
                  setError(null)
                }}
                className={`p-3 rounded-xl border text-left transition-all ${
                  perms.readMode === 'public'
                    ? 'border-blue-500 bg-blue-50/60 ring-1 ring-blue-200'
                    : 'border-slate-200 hover:border-slate-300'
                }`}
              >
                <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-800">
                  <LockOpen className="w-3.5 h-3.5 text-emerald-600" />
                  公开可读
                </div>
                <p className="text-[11px] text-slate-500 mt-1">任何人可直接打开查看，无需密码</p>
              </button>

              <button
                type="button"
                onClick={() => setPerms((p) => ({ ...p, readMode: 'password' }))}
                className={`p-3 rounded-xl border text-left transition-all ${
                  perms.readMode === 'password'
                    ? 'border-blue-500 bg-blue-50/60 ring-1 ring-blue-200'
                    : 'border-slate-200 hover:border-slate-300'
                }`}
              >
                <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-800">
                  <Lock className="w-3.5 h-3.5 text-amber-600" />
                  密码读取（加密）
                </div>
                <p className="text-[11px] text-slate-500 mt-1">必须输入打开密码才能查看内容</p>
              </button>
            </div>

            {perms.readMode === 'password' && (
              <div className="mt-3">
                <div className="relative">
                  <input
                    type={showReadPwd ? 'text' : 'password'}
                    value={perms.readPassword}
                    onChange={(e) => {
                      setPerms((p) => ({ ...p, readPassword: e.target.value }))
                      setError(null)
                    }}
                    placeholder="请输入打开/读取密码（必填）"
                    className="w-full px-3 py-2 pr-9 text-sm border border-slate-300 rounded-lg focus:outline-none focus:border-blue-500"
                    autoComplete="new-password"
                  />
                  <button
                    type="button"
                    onClick={() => setShowReadPwd((v) => !v)}
                    className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                  >
                    {showReadPwd ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                  </button>
                </div>
              </div>
            )}
          </div>

          {/* Write Permission */}
          <div>
            <label className="text-xs font-semibold text-slate-700 flex items-center gap-1.5 mb-2">
              <Shield className="w-3.5 h-3.5 text-slate-500" />
              写权限（编辑 / 修改权限）
            </label>
            <div className="grid grid-cols-2 gap-2.5">
              <button
                type="button"
                onClick={() => setPerms((p) => ({ ...p, writeMode: 'writable' }))}
                className={`p-3 rounded-xl border text-left transition-all ${
                  perms.writeMode === 'writable'
                    ? 'border-blue-500 bg-blue-50/60 ring-1 ring-blue-200'
                    : 'border-slate-200 hover:border-slate-300'
                }`}
              >
                <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-800">
                  <LockOpen className="w-3.5 h-3.5 text-emerald-600" />
                  允许写入 / 编辑
                </div>
                <p className="text-[11px] text-slate-500 mt-1">打开后可正常修改与保存文档</p>
              </button>

              <button
                type="button"
                onClick={() => setPerms((p) => ({ ...p, writeMode: 'readonly' }))}
                className={`p-3 rounded-xl border text-left transition-all ${
                  perms.writeMode === 'readonly'
                    ? 'border-blue-500 bg-blue-50/60 ring-1 ring-blue-200'
                    : 'border-slate-200 hover:border-slate-300'
                }`}
              >
                <div className="flex items-center gap-1.5 text-xs font-semibold text-slate-800">
                  <ShieldCheck className="w-3.5 h-3.5 text-rose-600" />
                  禁止写入（只读）
                </div>
                <p className="text-[11px] text-slate-500 mt-1">仅可浏览，禁止修改内容与结构</p>
              </button>
            </div>

            {perms.writeMode === 'readonly' && (
              <div className="mt-3">
                <div className="relative">
                  <input
                    type={showWritePwd ? 'text' : 'password'}
                    value={perms.writePassword}
                    onChange={(e) =>
                      setPerms((p) => ({ ...p, writePassword: e.target.value }))
                    }
                    placeholder="编辑解锁密码（可选；留空则随机强密码锁定只读）"
                    className="w-full px-3 py-2 pr-9 text-sm border border-slate-300 rounded-lg focus:outline-none focus:border-blue-500"
                    autoComplete="new-password"
                  />
                  <button
                    type="button"
                    onClick={() => setShowWritePwd((v) => !v)}
                    className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                  >
                    {showWritePwd ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                  </button>
                </div>
                <p className="text-[11px] text-slate-400 mt-1">
                  {docType === 'word'
                    ? '在 WPS / Word 中将强制开启只读保护，点击「停止保护」需输入此密码。'
                    : docType === 'excel'
                    ? '将锁定所有工作表单元格及工作簿结构，撤销工作表保护需输入此密码。'
                    : '将写入 PDF 所有者权限（AES-256），禁止修改内容、批注与重组页面。'}
                </p>
              </div>
            )}
          </div>

          {/* PDF Extra Permissions */}
          {docType === 'pdf' && isProtected && (
            <div className="bg-slate-50 border border-slate-200 rounded-xl p-3.5">
              <div className="text-xs font-semibold text-slate-700 mb-2">PDF 附加限制</div>
              <div className="flex items-center gap-6">
                <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={perms.allowPrint}
                    onChange={(e) => setPerms((p) => ({ ...p, allowPrint: e.target.checked }))}
                    className="rounded border-slate-300 text-rose-600 focus:ring-rose-500"
                  />
                  允许打印文档
                </label>
                <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={perms.allowCopy}
                    onChange={(e) => setPerms((p) => ({ ...p, allowCopy: e.target.checked }))}
                    className="rounded border-slate-300 text-rose-600 focus:ring-rose-500"
                  />
                  允许复制文字/内容
                </label>
              </div>
            </div>
          )}

          {/* Summary Banner */}
          <div className="rounded-xl bg-slate-50 border border-slate-200 px-3.5 py-2.5 text-xs text-slate-600 flex items-center justify-between">
            <span>当前导出策略：</span>
            <span className="font-semibold text-slate-800">
              {perms.readMode === 'password' ? '需密码读取' : '公开可读'} ·{' '}
              {perms.writeMode === 'readonly' ? '只读禁止编辑' : '允许自由编辑'}
            </span>
          </div>

          {error && (
            <div className="text-xs text-red-600 bg-red-50 border border-red-200 rounded-lg px-3 py-2">
              {error}
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-5 py-3.5 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2">
          <button
            type="button"
            onClick={onClose}
            disabled={exporting}
            className="px-4 py-2 text-xs font-medium rounded-lg border border-slate-200 bg-white text-slate-600 hover:bg-slate-100"
          >
            取消
          </button>
          <button
            type="submit"
            disabled={exporting}
            className={`px-4 py-2 text-xs font-semibold rounded-lg text-white flex items-center gap-1.5 shadow-xs disabled:opacity-50 ${accentBg}`}
          >
            <Download className="w-3.5 h-3.5" />
            {exporting ? '正在加密导出…' : `确认导出 ${ext}`}
          </button>
        </div>
      </form>
    </div>
  )
}
