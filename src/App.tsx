import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core'
import UniverPresetSheetsCoreZhCN from '@univerjs/preset-sheets-core/locales/zh-CN'
import {
  createUniver,
  FUniver,
  LocaleType,
  mergeLocales,
} from '@univerjs/presets'
import { useEffect, useRef } from 'react'

import '@univerjs/preset-sheets-core/lib/index.css'

export function App() {
  const containerRef = useRef<HTMLDivElement>(null)
  const univerAPIRef = useRef<FUniver>(null)

  useEffect(() => {
    const { univerAPI } = createUniver({
      locale: LocaleType.ZH_CN,
      locales: {
        [LocaleType.ZH_CN]: mergeLocales(UniverPresetSheetsCoreZhCN),
      },
      presets: [
        UniverSheetsCorePreset({
          container: containerRef.current!,
        }),
      ],
    })

    univerAPI.createWorkbook({})
    univerAPIRef.current = univerAPI

    return () => {
      univerAPI.dispose()
    }
  }, [])

  return (
    <>
      <button
        onClick={() => {
          const univerAPI = univerAPIRef.current
          if (!univerAPI) return
          const activeSheet = univerAPI.getActiveSheet()
          if (!activeSheet) return
          const unitId = activeSheet.worksheet.getWorkbook().getUnitId()
          const subUnitId = activeSheet.worksheet.getSheetId()
          univerAPIRef.current?.showRangeSelectorDialog({
            unitId,
            subUnitId,
            maxRangeCount: 1,
            callback(ranges) {
              console.log(`🚀 ~ useCardViewSetting ~ ranges:`, ranges)
              console.log('====')
            },
          })
        }}
      >
        select range
      </button>
      <div ref={containerRef} style={{ height: '100vh', width: '100vw' }} />
    </>
  )
}
