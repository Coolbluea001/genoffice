/**
 * Day counts of the date and bond functions. A basis is one of 0 (US 30/360), 1 (actual/actual),
 * 2 (actual/360), 3 (actual/365) and 4 (European 30/360).
 */
import { excelDateSerial } from '@univerjs/engine-formula'

const DAY_MS = 86_400_000

const isLeapYear = (year: number): boolean => new Date(Date.UTC(year, 1, 29)).getUTCMonth() === 1

/// Calendar date of a whole 1900-system serial. Serials below 60 sit one day later
/// because Excel counts a 29 February 1900 that never existed.
export function dateOf(serial: number): Date {
  return new Date(Date.UTC(1899, 11, serial < 60 ? 31 : 30) + serial * DAY_MS)
}

export const daysInMonth = (year: number, month: number): number =>
  new Date(Date.UTC(year, month + 1, 0)).getUTCDate()

export const isMonthEnd = (date: Date): boolean =>
  date.getUTCDate() === daysInMonth(date.getUTCFullYear(), date.getUTCMonth())

const isFebruaryEnd = (date: Date): boolean => date.getUTCMonth() === 1 && isMonthEnd(date)

export const monthsBetween = (from: Date, to: Date): number =>
  (to.getUTCFullYear() - from.getUTCFullYear()) * 12 + to.getUTCMonth() - from.getUTCMonth()

/// Days between two dates when every month has 30. The European count takes a
/// 31st as the 30th. The US one also does that with the end of February, but
/// with the second date only if the first one was moved too. For a whole coupon
/// period Excel moves both.
export function days360(from: number, to: number, method: 'european' | 'us' | 'period'): number {
  const start = dateOf(from)
  const end = dateOf(to)
  let startDay = start.getUTCDate()
  let endDay = end.getUTCDate()
  if (method === 'european') {
    endDay = Math.min(endDay, 30)
  } else {
    const both = method === 'period'
    if (isFebruaryEnd(end) && (both || isFebruaryEnd(start))) endDay = 30
    if (endDay === 31 && (both || startDay >= 30)) endDay = 30
    if (isFebruaryEnd(start)) startDay = 30
  }
  return monthsBetween(start, end) * 30 + endDay - Math.min(startDay, 30)
}

/// The days between two dates in order.
export function daysBetween(from: number, to: number, basis: number): number {
  if (basis === 0) return days360(from, to, 'us')
  return basis === 4 ? days360(from, to, 'european') : to - from
}

/// Days in the year for two dates in consecutive calendar years that are at
/// most one year apart; null for every other pair.
export function singleYearLength(from: number, to: number): 365 | 366 | null {
  const start = dateOf(from)
  const end = dateOf(to)
  const year = start.getUTCFullYear()
  if (end.getUTCFullYear() !== year + 1) return null
  const months = end.getUTCMonth() - start.getUTCMonth()
  if (months > 0 || (months === 0 && end.getUTCDate() > start.getUTCDate())) return null
  const hasLeapDay = [year, year + 1].some((candidate) => {
    if (!isLeapYear(candidate)) return false
    const leapDay = excelDateSerial(new Date(Date.UTC(candidate, 1, 29)))
    return from <= leapDay && leapDay <= to
  })
  return hasLeapDay ? 366 : 365
}

/// The days in a year for two dates in order. With actual/actual it is the average of all calendar
/// years they touch if they are more than a year apart.
export function yearLength(from: number, to: number, basis: number): number {
  if (basis !== 1) return basis === 3 ? 365 : 360
  const singleYear = singleYearLength(from, to)
  if (singleYear !== null) return singleYear
  const first = dateOf(from).getUTCFullYear()
  const last = dateOf(to).getUTCFullYear()
  const newYear = (year: number): number => excelDateSerial(new Date(Date.UTC(year, 0, 1)))
  return (newYear(last + 1) - newYear(first)) / (last - first + 1)
}

/// The time between two dates in order, in years.
export function yearFraction(from: number, to: number, basis: number): number {
  return daysBetween(from, to, basis) / yearLength(from, to, basis)
}
