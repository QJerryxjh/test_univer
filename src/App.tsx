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

/**
 * Bug repro: formula references are not updated when deleting rows on a
 * non-active sheet.
 *
 * Version: @univerjs/* 0.25.1
 *
 * Expected: after deleting the top 2 rows on Sheet1, the formula that was in
 * C4 (=sum(A4:B4)) should move to C2 and become =sum(A2:B2).
 *
 * Actual (bug path): when Sheet1 is NOT the active sheet at delete time, the
 * cell moves to C2 but the formula stays =sum(A4:B4).
 */
export function App() {
  const containerRef = useRef<HTMLDivElement>(null)
  const univerAPIRef = useRef<FUniver | null>(null)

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

  const seedFormulaOnSheet1 = () => {
    const workbook = univerAPIRef.current?.getActiveWorkbook()
    if (!workbook) return
    const sheet1 = workbook.getSheets()[0]
    if (!sheet1) return
    // A4=1, B4=2, C4==sum(A4:B4)
    sheet1.getRange('A4:C4').setValues([[1, 2, '=sum(A4:B4)']])
  }

  const deleteTop2RowsOnSheet1 = () => {
    const workbook = univerAPIRef.current?.getActiveWorkbook()
    if (!workbook) return
    const sheet1 = workbook.getSheets()[0]
    if (!sheet1) return
    sheet1.deleteRows(0, 2)
  }

  return (
    <div style={{ padding: 12, fontFamily: 'system-ui, sans-serif', fontSize: 14 }}>
      <h2 style={{ margin: '0 0 8px' }}>
        Bug repro: formula refs not updated when deleting rows on a non-active sheet
      </h2>
      <p style={{ margin: '0 0 16px', color: '#444' }}>
        Package: <code>@univerjs/*@0.25.1</code>. Click steps in order. After
        each path, check Sheet1 cell C2 (content moved up from C4).
      </p>

      <div
        style={{
          display: 'grid',
          gridTemplateColumns: '1fr 1fr',
          gap: 12,
          marginBottom: 12,
        }}
      >
        {/* ── Expected path: Sheet1 stays active ── */}
        <section style={{ padding: 12, border: '1px solid #c8e6c9', background: '#f1f8f1' }}>
          <strong>Path A — Expected (Sheet1 is active)</strong>
          <ol style={{ margin: '8px 0', paddingLeft: 20 }}>
            <li>
              <button onClick={seedFormulaOnSheet1}>
                Seed Sheet1!A4:C4 → 1, 2, =sum(A4:B4)
              </button>
            </li>
            <li>
              <button onClick={deleteTop2RowsOnSheet1}>
                Sheet1.deleteRows(0, 2) — while Sheet1 is active
              </button>
            </li>
          </ol>
          <div>
            <strong>Expected / Actual:</strong> C4 moves to C2, formula becomes{' '}
            <code>=sum(A2:B2)</code> ✅
          </div>
        </section>

        {/* ── Bug path: delete while another sheet is active ── */}
        <section style={{ padding: 12, border: '1px solid #ffcdd2', background: '#fff5f5' }}>
          <strong>Path B — Bug (delete while another sheet is active)</strong>
          <ol style={{ margin: '8px 0', paddingLeft: 20 }}>
            <li>
              <button onClick={seedFormulaOnSheet1}>
                Seed Sheet1!A4:C4 → 1, 2, =sum(A4:B4)
              </button>
            </li>
            <li>
              <button
                onClick={() => {
                  const workbook = univerAPIRef.current?.getActiveWorkbook()
                  if (!workbook) return
                  workbook.insertSheet('New Sheet')
                  workbook.setActiveSheet('New Sheet')
                }}
              >
                Insert &quot;New Sheet&quot; and switch to it
              </button>
            </li>
            <li>
              <button
                onClick={() => {
                  const workbook = univerAPIRef.current?.getActiveWorkbook()
                  if (!workbook) return
                  const sheet1 = workbook.getSheets()[0]
                  if (!sheet1) return
                  // Keep active sheet as "New Sheet"; mutate Sheet1 in background
                  const previousActiveSheet = workbook.getActiveSheet()
                  sheet1.deleteRows(0, 2)
                  workbook.setActiveSheet(previousActiveSheet)
                }}
              >
                Sheet1.deleteRows(0, 2) — while &quot;New Sheet&quot; is active
              </button>
            </li>
          </ol>
          <div>
            <strong>Expected:</strong> C4 moves to C2, formula becomes{' '}
            <code>=sum(A2:B2)</code>
            <br />
            <strong>Actual (bug):</strong> C4 moves to C2, but formula stays{' '}
            <code>=sum(A4:B4)</code> ❌
          </div>
        </section>
      </div>

      <div
        ref={containerRef}
        style={{ height: 'calc(100vh - 260px)', width: '100%', border: '1px solid #ddd' }}
      />
    </div>
  )
}
