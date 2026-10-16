import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core'
import UniverPresetSheetsCoreZhCN from '@univerjs/preset-sheets-core/locales/zh-CN'
import {
  createUniver,
  FUniver,
  LocaleType,
  mergeLocales,
} from '@univerjs/presets'
import { useEffect, useRef, useState } from 'react'
import { UniverSheetsDrawingPreset } from '@univerjs/preset-sheets-drawing'

import '@univerjs/preset-sheets-core/lib/index.css'

export function App() {
  const containerRef = useRef<HTMLDivElement>(null)
  const [univerAPI, setUniverAPI] = useState<FUniver | null>(null)
  const floatDomId = useRef<string | null>(null)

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
        UniverSheetsDrawingPreset(),
      ],
    })
    univerAPI?.registerComponent('customFloatDOM', () => {
      return <div>float dom content</div>
    })

    univerAPI.createWorkbook({})
    setUniverAPI(univerAPI)

    return () => {
      univerAPI.dispose()
    }
  }, [])

  return (
    <>
      <button
        onClick={() => {
          const worksheet = univerAPI?.getActiveSheet()?.worksheet
          const range = worksheet?.getRange(1, 1, 1, 1)
          if (!range) return
          const dispose = worksheet?.addFloatDomToRange(
            range,
            {
              componentKey: 'customFloatDOM',
            },
            {}
          )
          if (!dispose) return
          floatDomId.current = dispose?.id
        }}
      >
        插入 float dom
      </button>
      <button
        onClick={() => {
          const originSheetFloatDomId = floatDomId.current
          const worksheet = univerAPI?.getActiveSheet()?.worksheet
          if (!worksheet || !originSheetFloatDomId) return
          console.log(worksheet?.getAllFloatDoms())
        }}
      >
        获取所有float dom
      </button>
      <div ref={containerRef} style={{ height: '80vh', width: '100vw' }} />
    </>
  )
}
