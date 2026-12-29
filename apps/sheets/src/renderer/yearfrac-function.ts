/**
 * YEARFRAC with basis 0 (US 30/360), and with basis 1 (actual/actual) over at
 * most one year.
 *
 * With basis 0 the last day of February counts as the 30th. Univer does that
 * for the first date only, so 28 February 2023 to 29 February 2024 is 0.9972.
 *
 * With basis 1 Univer divides the days by the average length of every calendar year the
 * dates touch, so 1 January 2023 to 1 January 2024 is 365 / 365.5 = 0.9986 and
 * INT() of it is 0 full years. OpenFormula 1.2 (4.11.7.7) averages only spans
 * longer than a year. A shorter one has a single year length: 366 days when a
 * 29 February falls in it, 365 otherwise.
 *
 * The builtin keeps the argument checks, the day count and all other cases:
 * dates in the same calendar year already have one year length, and longer
 * spans are averaged there too.
 */
import {
  FUNCTION_NAMES_DATE,
  IFunctionService,
  NumberValueObject,
  functionDate,
  type ArrayValueObject,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import { singleYearLength, yearFraction } from './day-count'
import type { UniverRuntime } from './univer-state'

type FunctionCtor = new (name: string) => BaseFunction

export function scalar(value: BaseValueObject): BaseValueObject {
  return value.isArray() ? (value as ArrayValueObject).getFirstCell() : value
}

export function createYearfracExecutor(): BaseFunction | null {
  const YearfracBuiltin = functionDate.find(
    ([, name]) => name === FUNCTION_NAMES_DATE.YEARFRAC,
  )?.[0] as FunctionCtor | undefined
  if (!YearfracBuiltin) return null

  class YearfracFunction extends YearfracBuiltin {
    override calculate(
      startDate: BaseValueObject,
      endDate: BaseValueObject,
      basis?: BaseValueObject,
    ): BaseValueObject {
      const builtin = (...args: BaseValueObject[]): BaseValueObject =>
        super.calculate(...args) as BaseValueObject
      const result = basis ? builtin(startDate, endDate, basis) : builtin(startDate, endDate)
      if (result.isError()) return result
      const basisValue = basis ? Math.floor(Number(scalar(basis).getValue())) : 0
      if (basisValue !== 0 && basisValue !== 1) return result

      // Basis 3 is days / 365, so counting from serial 0 reads a date the way
      // the builtin does, date text included.
      const zero = NumberValueObject.create(0)
      const actual365 = NumberValueObject.create(3)
      const serials = [startDate, endDate].map((date) =>
        // The nudge undoes the rounding of / 365 * 365 before the time is cut off.
        Math.floor(Number(builtin(zero, date, actual365).getValue()) * 365 + 1e-6),
      )
      const from = Math.min(...serials)
      const to = Math.max(...serials)
      if (basisValue === 0) return NumberValueObject.create(yearFraction(from, to, 0))
      const yearDays = singleYearLength(from, to)
      return yearDays === null ? result : NumberValueObject.create((to - from) / yearDays)
    }
  }

  return new YearfracFunction(FUNCTION_NAMES_DATE.YEARFRAC)
}

export function installYearfracFix(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const name = FUNCTION_NAMES_DATE.YEARFRAC
  const original = functionService.getExecutor(name) ?? undefined
  const executor = createYearfracExecutor()
  if (!executor) return { dispose() {} }
  functionService.registerExecutors(executor)
  // The builtins land in the registry a tick after the plugin registers, so a
  // registration made now can be overwritten by them.
  const timer = setTimeout(() => {
    if (functionService.getExecutor(name) !== executor) {
      functionService.registerExecutors(executor)
    }
  }, 0)
  return {
    dispose() {
      clearTimeout(timer)
      if (original) functionService.registerExecutors(original)
    },
  }
}
