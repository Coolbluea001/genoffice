import { LocaleType, LogLevel, Univer, UniverInstanceType } from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import {
  FUNCTION_NAMES_FINANCIAL,
  IFunctionService,
  UniverFormulaEnginePlugin,
} from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { installAmorlincFix } from '../src/renderer/amorlinc-function'
import type { UniverRuntime } from '../src/renderer/univer-state'

// Excel
const twoYears = 'DATE(1998,2,28),DATE(2000,2,29)'
const elevenYears = 'DATE(1998,2,28),DATE(2009,6,30)'
const wrongBefore: [formula: string, expected: number][] = [
  [`=AMORLINC(100,${twoYears},10,0,0.07,0)`, 14],
  [`=AMORLINC(100,${twoYears},10,0,0.07,1)`, 14],
  [`=AMORLINC(100,${twoYears},10,0,0.07,3)`, 14],
  [`=AMORLINC(100,${twoYears},10,11.3,0.07,3)`, 6],
  // the first period writes off everything
  [`=AMORLINC(100,${elevenYears},10,0,0.1,0)`, 90],
  // a part of the first year
  [`=AMORLINC(100,${elevenYears},10,0.3,0.1,3)`, 10],
]
const unchanged: [formula: string, expected: number | string][] = [
  // Excel's documented example
  ['=AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)', 360],
  [`=AMORLINC(100,${twoYears},10,0,0.07,4)`, 14.01944444444],
  [`=AMORLINC(100,${twoYears},10,1,0.07,0)`, 7],
  [`=AMORLINC(100,${twoYears},10,1,0.07,2)`, '#NUM!'],
  [`=AMORLINC(100,${twoYears},10,1,0)`, '#NUM!'],
  ['=AMORLINC(100,DATE(2000,2,29),DATE(1998,2,28),10,1,0.07)', '#NUM!'],
  ['=AMORLINC(100,"soon",DATE(1998,2,28),10,1,0.07)', '#VALUE!'],
  [`=AMORLINC(NA(),${twoYears},10,1,0.07)`, '#N/A'],
]
const all = [...wrongBefore, ...unchanged]

describe('AMORLINC', () => {
  let univer: Univer
  let api: FUniver
  let installed: { dispose(): void }

  beforeAll(async () => {
    univer = new Univer({ locale: LocaleType.EN_US, locales: {}, logLevel: LogLevel.ERROR })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)
    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb',
      sheetOrder: ['s1'],
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 30, columnCount: 5, cellData: {} } },
    })
    installed = installAmorlincFix({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    all.forEach(([formula], row) => sheet.getRange(row, 0).setFormula(formula))
    await new Promise((resolve) => setTimeout(resolve, 1000))
  }, 30_000)

  afterAll(() => univer.dispose())

  it.each(all.map(([formula, expected], row) => [formula, expected, row] as const))(
    '%s',
    (_formula, expected, row) => {
      const value = api.getActiveWorkbook()!.getActiveSheet().getRange(row, 0).getValue()
      if (typeof expected === 'number') expect(value).toBeCloseTo(expected, 8)
      else expect(value).toBe(expected)
    },
  )

  it('puts the builtin back on dispose', () => {
    const service = univer.__getInjector().get(IFunctionService)
    const patched = service.getExecutor(FUNCTION_NAMES_FINANCIAL.AMORLINC)
    installed.dispose()
    expect(service.getExecutor(FUNCTION_NAMES_FINANCIAL.AMORLINC)).not.toBe(patched)
  })
})
