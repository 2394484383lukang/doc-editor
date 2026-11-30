import React, { useEffect, useImperativeHandle, useRef } from 'react'
import {
  CommandType,
  createUniver,
  defaultTheme,
  LocaleType,
  mergeLocales,
  type IWorkbookData,
} from '@univerjs/presets'
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core'
import UniverPresetSheetsCoreZhCN from '@univerjs/preset-sheets-core/locales/zh-CN'
import '@univerjs/preset-sheets-core/lib/index.css'

import { UniverSheetsFilterPreset } from '@univerjs/preset-sheets-filter'
import UniverPresetSheetsFilterZhCN from '@univerjs/preset-sheets-filter/locales/zh-CN'
import '@univerjs/preset-sheets-filter/lib/index.css'

import { UniverSheetsSortPreset } from '@univerjs/preset-sheets-sort'
import UniverPresetSheetsSortZhCN from '@univerjs/preset-sheets-sort/locales/zh-CN'
import '@univerjs/preset-sheets-sort/lib/index.css'

import { UniverSheetsConditionalFormattingPreset } from '@univerjs/preset-sheets-conditional-formatting'
import UniverPresetSheetsConditionalFormattingZhCN from '@univerjs/preset-sheets-conditional-formatting/locales/zh-CN'
import '@univerjs/preset-sheets-conditional-formatting/lib/index.css'

import { UniverSheetsDataValidationPreset } from '@univerjs/preset-sheets-data-validation'
import UniverPresetSheetsDataValidationZhCN from '@univerjs/preset-sheets-data-validation/locales/zh-CN'
import '@univerjs/preset-sheets-data-validation/lib/index.css'

import { UniverSheetsFindReplacePreset } from '@univerjs/preset-sheets-find-replace'
import UniverPresetSheetsFindReplaceZhCN from '@univerjs/preset-sheets-find-replace/locales/zh-CN'
import '@univerjs/preset-sheets-find-replace/lib/index.css'

export interface ExcelEditorHandle {
  getLatestData: () => Partial<IWorkbookData>
}

interface ExcelEditorProps {
  docId: string
  docName: string
  initialData: Partial<IWorkbookData>
  onDirtyChange: (next: Partial<IWorkbookData>) => void
  onMarkDirty: () => void
}

const MERGED_ZH_CN_LOCALE = mergeLocales(
  UniverPresetSheetsCoreZhCN,
  UniverPresetSheetsFilterZhCN,
  UniverPresetSheetsSortZhCN,
  UniverPresetSheetsConditionalFormattingZhCN,
  UniverPresetSheetsDataValidationZhCN,
  UniverPresetSheetsFindReplaceZhCN,
)

export const ExcelEditor = React.memo(
  React.forwardRef<ExcelEditorHandle, ExcelEditorProps>(
    ({ docId, initialData, onDirtyChange, onMarkDirty }, ref) => {
      const containerRef = useRef<HTMLDivElement>(null)
      const saveWorkbookRef = useRef<(() => Partial<IWorkbookData>) | null>(null)
      const syncTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
      const dirtyNotifiedRef = useRef(false)
      const initialDataRef = useRef(initialData)
      initialDataRef.current = initialData

      const onDirtyChangeRef = useRef(onDirtyChange)
      const onMarkDirtyRef = useRef(onMarkDirty)
      onDirtyChangeRef.current = onDirtyChange
      onMarkDirtyRef.current = onMarkDirty

      useEffect(() => {
        const host = containerRef.current
        if (!host) return

        // Create a dedicated mount node per effect lifecycle so React StrictMode's
        // async unmount of a previous Univer root never wipes out the newly mounted root.
        const mountEl = document.createElement('div')
        mountEl.style.width = '100%'
        mountEl.style.height = '100%'
        host.appendChild(mountEl)
        dirtyNotifiedRef.current = false

        const { univer, univerAPI } = createUniver({
          locale: LocaleType.ZH_CN,
          locales: {
            [LocaleType.ZH_CN]: MERGED_ZH_CN_LOCALE,
          },
          theme: defaultTheme,
          presets: [
            UniverSheetsCorePreset({
              container: mountEl,
              header: true,
              toolbar: true,
              formulaBar: true,
              contextMenu: true,
              footer: {
                sheetBar: true,
                statisticBar: true,
                menus: true,
                zoomSlider: true,
              },
            }),
            UniverSheetsFilterPreset(),
            UniverSheetsSortPreset(),
            UniverSheetsConditionalFormattingPreset(),
            UniverSheetsDataValidationPreset(),
            UniverSheetsFindReplacePreset(),
          ],
        })

        const snapshotCopy = JSON.parse(
          JSON.stringify(initialDataRef.current),
        ) as Partial<IWorkbookData>
        const workbook = univerAPI.createWorkbook(snapshotCopy)

        saveWorkbookRef.current = () => {
          try {
            return workbook.save()
          } catch {
            return initialDataRef.current
          }
        }

        // Ignore initial formula calculation / bootstrap mutations during mount
        let ready = false
        const readyTimer = setTimeout(() => {
          ready = true
        }, 400)

        const disposable = univerAPI.addEvent(univerAPI.Event.CommandExecuted, (event) => {
          if (!ready) return
          if (event.type !== CommandType.MUTATION) return
          // Skip transient UI/selection/formula-engine internal cache mutations
          const id = event.id || ''
          if (
            id.includes('selection') ||
            id.includes('viewport') ||
            id.includes('scroll') ||
            id.includes('formula.mutation.set-formula-calculation')
          ) {
            return
          }

          if (!dirtyNotifiedRef.current) {
            dirtyNotifiedRef.current = true
            onMarkDirtyRef.current()
          }

          if (syncTimerRef.current) clearTimeout(syncTimerRef.current)
          syncTimerRef.current = setTimeout(() => {
            dirtyNotifiedRef.current = false
            if (saveWorkbookRef.current) {
              onDirtyChangeRef.current(saveWorkbookRef.current())
            }
          }, 800)
        })

        return () => {
          clearTimeout(readyTimer)
          if (syncTimerRef.current) {
            clearTimeout(syncTimerRef.current)
            syncTimerRef.current = null
          }
          saveWorkbookRef.current = null
          disposable.dispose()
          if (mountEl.parentNode === host) {
            host.removeChild(mountEl)
          }
          // Defer Univer's internal React root.unmount() out of React's commit phase
          setTimeout(() => {
            try {
              univer.dispose()
            } catch {
              // Ignore teardown noise
            }
          }, 0)
        }
      }, [docId])

      useImperativeHandle(
        ref,
        () => ({
          getLatestData: () => {
            if (syncTimerRef.current) {
              clearTimeout(syncTimerRef.current)
              syncTimerRef.current = null
            }
            dirtyNotifiedRef.current = false
            if (saveWorkbookRef.current) {
              return saveWorkbookRef.current()
            }
            return initialDataRef.current
          },
        }),
        [],
      )

      return (
        <div className="flex-1 flex flex-col min-h-0 bg-white relative overflow-hidden">
          <div ref={containerRef} className="w-full h-full flex-1" />
        </div>
      )
    },
  ),
)
