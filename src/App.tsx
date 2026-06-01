import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core'
import UniverPresetSheetsCoreZhCN from '@univerjs/preset-sheets-core/locales/zh-CN'
import {
  BorderStyleTypes,
  BorderType,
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
          // 合并C3：D3单元格，并且合并C4:D4单元格
          const sheet = univerAPIRef.current?.getActiveSheet()
          if (!sheet) return
          const range = sheet.worksheet.getRange('C3:D3')
          range.merge()
          const range2 = sheet.worksheet.getRange('C4:D4')
          range2.merge()
          // 设置C3:E5区域边框为外边框
          const range3 = sheet.worksheet.getRange('C3:E5')
          range3.setBorder(BorderType.OUTSIDE, BorderStyleTypes.THIN)
        }}
      >
        merge border
      </button>
      <div ref={containerRef} style={{ height: '100vh', width: '100vw' }} />
    </>
  )
}
