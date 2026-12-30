/**
 * AMORLINC, the straight line depreciation of the French accounting system.
 *
 * Univer has another year length and another day count for the first period. If that period uses up
 * the whole value, it writes off too much or nothing. It also takes a part of the first year for a
 * whole one.
 *
 * The builtin keeps the argument checks.
 */
import {
  FUNCTION_NAMES_FINANCIAL,
  IFunctionService,
  NumberValueObject,
  functionFinancial,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import { builtinOf, serialOf } from './coupon-functions'
import { dateOf, daysBetween } from './day-count'
import type { UniverRuntime } from './univer-state'
import { scalar } from './yearfrac-function'

const isLeapDay = (date: Date): boolean => date.getUTCMonth() === 1 && date.getUTCDate() === 29

/// The time from the purchase to the end of the first period, in years. A 29 February counts as the
/// 28th unless all months have 30 days.
function firstYears(purchase: number, periodEnd: number, basis: number): number {
  if (basis === 0 || basis === 4) return daysBetween(purchase, periodEnd, basis) / 360
  const [from, to] = [purchase, periodEnd].map((serial) =>
    isLeapDay(dateOf(serial)) ? serial - 1 : serial,
  )
  const year = dateOf(purchase).getUTCFullYear()
  const isLeapYear = new Date(Date.UTC(year, 1, 29)).getUTCMonth() === 1
  return (to! - from!) / (basis === 1 && isLeapYear ? 366 : 365)
}

function amorlinc(
  cost: number,
  purchase: number,
  periodEnd: number,
  salvage: number,
  period: number,
  rate: number,
  basis: number,
): number {
  const yearly = cost * rate
  // Excel does not look at what is left for a part of the first year.
  if (period > 0 && period < 1) return yearly
  const whole = Math.floor(period)
  if (whole > Math.ceil(1 / rate)) return 0
  const total = cost - salvage
  // A purchase on the last day of the period counts as a whole year.
  const first = Math.min(firstYears(purchase, periodEnd, basis) * yearly || yearly, total)
  if (whole === 0) return first
  return Math.max(0, Math.min(yearly, total - first - yearly * (whole - 1)))
}

export function createAmorlincExecutors(): BaseFunction[] {
  const Builtin = builtinOf(functionFinancial, FUNCTION_NAMES_FINANCIAL.AMORLINC)
  if (!Builtin) return []
  class Amorlinc extends Builtin {
    override calculate(...args: BaseValueObject[]): BaseValueObject {
      const result = super.calculate(...args) as BaseValueObject
      if (result.isError()) return result
      const numberOf = (index: number): number =>
        args[index] ? Number(scalar(args[index]).getValue()) : 0
      return NumberValueObject.create(
        amorlinc(
          numberOf(0),
          serialOf(args[1]!),
          serialOf(args[2]!),
          numberOf(3),
          numberOf(4),
          numberOf(5),
          Math.floor(numberOf(6)),
        ),
      )
    }
  }
  return [new Amorlinc(FUNCTION_NAMES_FINANCIAL.AMORLINC)]
}

export function installAmorlincFix(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const executors = createAmorlincExecutors()
  const originals = executors.map((executor) => functionService.getExecutor(executor.name))
  functionService.registerExecutors(...executors)
  // The builtin functions can be registered after this.
  const timer = setTimeout(() => {
    const stale = executors.filter(
      (executor) => functionService.getExecutor(executor.name) !== executor,
    )
    if (stale.length > 0) functionService.registerExecutors(...stale)
  }, 0)
  return {
    dispose() {
      clearTimeout(timer)
      for (const original of originals) {
        if (original) functionService.registerExecutors(original)
      }
    },
  }
}
