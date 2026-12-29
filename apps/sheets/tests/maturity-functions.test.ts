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

import { installMaturityFix } from '../src/renderer/maturity-functions'
import type { UniverRuntime } from '../src/renderer/univer-state'

// Excel. The interest since the issue is paid at the maturity.
const interestAtMaturity: [formula: string, expected: number][] = [
  ['=PRICEMAT(A1,A2,A3,0.07,0.03,1)', 116.6181374311],
  ['=PRICEMAT(A1,A2,A3,0.07,0.1,0)', 78.36166838577],
  ['=PRICEMAT(DATE(2007,10,31),DATE(2010,6,30),DATE(1990,3,4),0.07,0.1,1)', 67.6825184305],
  ['=YIELDMAT(A1,A2,A3,0.07,75,1)', 0.1086359174013],
  ['=YIELDMAT(A1,A2,A3,0.07,130,0)', 0.01357711431943],
  ['=YIELDMAT(DATE(1993,2,28),DATE(2008,2,29),DATE(1990,3,4),0.1,130,0)', 0.05005445444294],
]

// Excel. The first half of the dates are two ends of February, the others less than a year apart.
const twoFebruaries = 'DATE(1993,2,28),DATE(2008,2,29)'
const oneWinter = 'DATE(2007,10,31),DATE(2008,2,29)'
const discount: [formula: string, expected: number][] = [
  [`=DISC(${twoFebruaries},100,130,0)`, 0.01538461538462],
  [`=INTRATE(${twoFebruaries},100,130,0)`, 0.02],
  [`=RECEIVED(${twoFebruaries},100,0.01,0)`, 117.6470588235],
  [`=PRICEDISC(${twoFebruaries},0.01,100)`, 85],
  [`=YIELDDISC(${twoFebruaries},100,67,0)`, -0.022],
  ['=ACCRINTM(DATE(1993,2,28),DATE(1995,2,28),0.07,10000,0)', 1400],
  [`=DISC(${oneWinter},100,130,1)`, 0.6980292434838],
  [`=INTRATE(${oneWinter},100,130,1)`, 0.9074380165289],
  [`=RECEIVED(${oneWinter},100,0.25,1)`, 109.0096798213],
  [`=PRICEDISC(${oneWinter},0.01,100,1)`, 99.6693989071],
  [`=YIELDDISC(${oneWinter},100,67,1)`, -0.9981818181818],
  ['=ACCRINTM(DATE(1995,5,31),DATE(1996,3,30),0.07,10000,1)', 581.4207650273],
]

const unchanged: [formula: string, expected: number | string][] = [
  // Excel's documented examples
  ['=PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0)', 99.98449887555694],
  ['=YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0)', 0.0609543336915],
  ['=PRICEDISC(DATE(2008,2,16),DATE(2008,3,1),0.0525,100,2)', 99.79583333333333],
  ['=YIELDDISC(DATE(2008,2,16),DATE(2008,3,1),99.795,100,2)', 0.05282257198685834],
  ['=RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000000,0.0575,2)', 1014584.6544071021],
  ['=INTRATE(DATE(2008,2,15),DATE(2008,5,15),1000000,1014420,2)', 0.05768],
  ['=ACCRINTM(DATE(2008,4,1),DATE(2008,6,15),0.1,1000,3)', 20.54794520547945],
  ['=PRICEDISC("2008-02-16","2008-03-01",0.0525,100,2)', 99.79583333333333],
  // a discount of more than everything
  ['=RECEIVED(DATE(2008,2,15),DATE(2028,2,15),100,0.05)', '#NUM!'],
  ['=RECEIVED(DATE(2008,2,15),DATE(2029,2,15),100,0.05)', '#NUM!'],
  ['=DISC(DATE(2008,5,15),DATE(2008,2,15),97,100)', '#NUM!'],
  ['=PRICEMAT(A1,A2,A3,0.07,-0.1)', '#NUM!'],
  ['=YIELDMAT(A1,"soon",A3,0.07,75)', '#VALUE!'],
  ['=ACCRINTM(NA(),A2,0.07,1000)', '#N/A'],
]

const all = [...interestAtMaturity, ...discount, ...unchanged]

describe('securities that pay at the maturity', () => {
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
      sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 60, columnCount: 5, cellData: {} } },
    })
    installed = installMaturityFix({ univer } as unknown as UniverRuntime)
    await new Promise((resolve) => setTimeout(resolve, 0))
    api = FUniver.newAPI(univer)
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    // settlement, maturity and issue
    const dates = ['1993,12,31', '2000,2,28', '1990,3,4']
    dates.forEach((date, row) => sheet.getRange(row, 0).setFormula(`=DATE(${date})`))
    all.forEach(([formula], row) => sheet.getRange(row, 1).setFormula(formula))
    await new Promise((resolve) => setTimeout(resolve, 1500))
  }, 30_000)

  afterAll(() => univer.dispose())

  it.each(all.map(([formula, expected], row) => [formula, expected, row] as const))(
    '%s',
    (_formula, expected, row) => {
      const value = api.getActiveWorkbook()!.getActiveSheet().getRange(row, 1).getValue()
      if (typeof expected === 'number') expect(value).toBeCloseTo(expected, 8)
      else expect(value).toBe(expected)
    },
  )

  it('puts the builtins back on dispose', () => {
    const service = univer.__getInjector().get(IFunctionService)
    const patched = service.getExecutor(FUNCTION_NAMES_FINANCIAL.PRICEMAT)
    installed.dispose()
    expect(service.getExecutor(FUNCTION_NAMES_FINANCIAL.PRICEMAT)).not.toBe(patched)
  })
})
