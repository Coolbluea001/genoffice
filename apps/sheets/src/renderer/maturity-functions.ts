/**
 * DISC, INTRATE, RECEIVED, PRICEDISC, YIELDDISC, ACCRINTM, PRICEMAT and YIELDMAT, for securities that
 * pay everything at the maturity.
 *
 * All of them need the time between two dates in years. Univer has another year length for
 * actual/actual if the dates are at most a year apart, and another count of days between two ends of
 * February with 30 days a month. PRICEMAT and YIELDMAT took the length of the year of the settlement
 * instead of the years since the issue.
 *
 * The builtins keep the argument checks.
 */
import {
  ErrorType,
  ErrorValueObject,
  FUNCTION_NAMES_FINANCIAL,
  IFunctionService,
  NumberValueObject,
  functionFinancial,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import { builtinOf, serialOf } from './coupon-functions'
import { daysBetween, yearFraction, yearLength } from './day-count'
import type { UniverRuntime } from './univer-state'
import { scalar } from './yearfrac-function'

/// `years` is the time between the two dates of the function.
type DiscountFunction = (years: number, first: number, second: number) => number

const discountFunctions: [name: string, calculate: DiscountFunction][] = [
  [
    FUNCTION_NAMES_FINANCIAL.DISC,
    (years, price, redemption) => (redemption - price) / redemption / years,
  ],
  [
    FUNCTION_NAMES_FINANCIAL.INTRATE,
    (years, investment, redemption) => (redemption - investment) / investment / years,
  ],
  [
    FUNCTION_NAMES_FINANCIAL.RECEIVED,
    (years, investment, discount) => {
      const left = 1 - discount * years
      return left > 0 ? investment / left : NaN
    },
  ],
  [
    FUNCTION_NAMES_FINANCIAL.PRICEDISC,
    (years, discount, redemption) => redemption * (1 - discount * years),
  ],
  [
    FUNCTION_NAMES_FINANCIAL.YIELDDISC,
    (years, price, redemption) => (redemption / price - 1) / years,
  ],
  [FUNCTION_NAMES_FINANCIAL.ACCRINTM, (years, rate, par) => par * rate * years],
]

/// The times of a security that pays its interest at the maturity, in years.
interface InterestAtMaturity {
  /// From the issue to the settlement.
  accrued: number
  /// From the issue to the maturity.
  total: number
}

/// Excel divides all days by the year length of the time from the issue to the settlement. The days
/// after the settlement are what the ones before it leave.
function splitTerm(
  issue: number,
  settlement: number,
  maturity: number,
  basis: number,
): InterestAtMaturity {
  const yearDays = yearLength(issue, settlement, basis)
  return {
    accrued: daysBetween(issue, settlement, basis) / yearDays,
    total: daysBetween(issue, maturity, basis) / yearDays,
  }
}

const interestFunctions: [
  name: string,
  calculate: (term: InterestAtMaturity, rate: number, given: number) => number,
][] = [
  [
    FUNCTION_NAMES_FINANCIAL.PRICEMAT,
    ({ accrued, total }, rate, yieldRate) =>
      (100 * (1 + total * rate)) / (1 + (total - accrued) * yieldRate) - 100 * accrued * rate,
  ],
  [
    FUNCTION_NAMES_FINANCIAL.YIELDMAT,
    ({ accrued, total }, rate, price) =>
      ((1 + total * rate) / (price / 100 + accrued * rate) - 1) / (total - accrued),
  ],
]

function createExecutor(
  name: string,
  dates: number,
  calculate: (serials: number[], basis: number, first: number, second: number) => number,
): BaseFunction[] {
  const Builtin = builtinOf(functionFinancial, name)
  if (!Builtin) return []
  class MaturityFunction extends Builtin {
    override calculate(...args: BaseValueObject[]): BaseValueObject {
      const result = super.calculate(...args) as BaseValueObject
      if (result.isError()) return result
      const numberOf = (index: number): number =>
        args[index] ? Number(scalar(args[index]).getValue()) : 0
      const serials = args.slice(0, dates).map(serialOf)
      const basis = Math.floor(numberOf(dates + 2))
      const value = calculate(serials, basis, numberOf(dates), numberOf(dates + 1))
      return Number.isFinite(value)
        ? NumberValueObject.create(value)
        : ErrorValueObject.create(ErrorType.NUM)
    }
  }
  return [new MaturityFunction(name)]
}

export function createMaturityExecutors(): BaseFunction[] {
  return [
    ...discountFunctions.flatMap(([name, calculate]) =>
      createExecutor(name, 2, ([from, to], basis, first, second) =>
        calculate(yearFraction(from!, to!, basis), first, second),
      ),
    ),
    ...interestFunctions.flatMap(([name, calculate]) =>
      createExecutor(name, 3, ([settlement, maturity, issue], basis, rate, given) =>
        calculate(splitTerm(issue!, settlement!, maturity!, basis), rate, given),
      ),
    ),
  ]
}

export function installMaturityFix(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const executors = createMaturityExecutors()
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
