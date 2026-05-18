import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core'
import UniverPresetSheetsCoreZhCN from '@univerjs/preset-sheets-core/locales/zh-CN'
import {
  createUniver,
  FUniver,
  LocaleType,
  mergeLocales,
  Univer,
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
          const worksheet = univerAPIRef.current?.getActiveSheet()?.worksheet
          if (!worksheet) return
          const dataRange = worksheet.getDataRange()
          const cellDatas = dataRange.getCellDatas()
          console.log('getDataRange cell datas', cellDatas)
          console.log('dataRange.getA1Notation()', dataRange.getA1Notation())
        }}
      >
        取值
      </button>
      <div ref={containerRef} style={{ height: '100vh', width: '100vw' }} />
    </>
  )
}
