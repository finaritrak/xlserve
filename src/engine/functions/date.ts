/**
 * Date and time functions. Dates are serial numbers, as in Excel.
 * @packageDocumentation
 */
import { ERR, dateToSerial, isError, serialToDate, toNumber, type Scalar, type Value } from "../values.js";
import { eager, num, scalar, scalars, type Registry } from "./helpers.js";

/** Wrap a one-argument date function: coerce to a serial and reject negatives with #NUM!. */
const d1 = (fn: (serial: number) => Scalar) =>
  scalar(1, 1, (a) => {
    const n = toNumber(a);
    if (isError(n)) return n;
    return n < 0 ? ERR.NUM : fn(n);
  });

/** Last day of a month (month may overflow). */
function endOfMonth(year: number, month: number): number {
  return dateToSerial(year, month + 1, 1) - 1;
}

/** Add whole months, clamping the day (Jan 31 + 1 month = Feb 28/29). */
function addMonths(serial: number, months: number): number {
  const { year, month, day } = serialToDate(serial);
  const last = serialToDate(endOfMonth(year, month + months)).day;
  return dateToSerial(year, month + months, Math.min(day, last));
}

/** Day of week, 0 = Sunday. */
const dow = (serial: number) => (Math.floor(serial) + 6) % 7;

/** Collect holiday serials from an optional argument. */
function holidays(v: Value | undefined): Set<number> | Scalar {
  const out = new Set<number>();
  if (v == null) return out;
  for (const x of scalars([v])) {
    if (x === null) continue;
    const n = toNumber(x);
    if (isError(n)) return n;
    out.add(Math.floor(n));
  }
  return out;
}

/** Register the date functions. */
export function registerDate(r: Registry): void {
  r.set("DATE", scalar(3, 3, (y, m, d) => {
    let year = toNumber(y);
    const month = toNumber(m);
    const day = toNumber(d);
    if (isError(year)) return year;
    if (isError(month)) return month;
    if (isError(day)) return day;
    year = Math.trunc(year);
    if (year < 1900) year += 1900; // Excel: DATE(26,1,1) is 1926-01-01
    if (year > 9999) return ERR.NUM;
    const s = dateToSerial(year, Math.trunc(month), Math.trunc(day));
    return s < 0 ? ERR.NUM : s;
  }));
  r.set("TIME", scalar(3, 3, (h, m, s) => {
    const x = [toNumber(h), toNumber(m), toNumber(s)];
    for (const v of x) if (isError(v)) return v;
    const total = ((x[0] as number) * 3600 + (x[1] as number) * 60 + (x[2] as number)) / 86400;
    return total < 0 ? ERR.NUM : total % 1;
  }));
  r.set("YEAR", d1((s) => serialToDate(s).year));
  r.set("MONTH", d1((s) => serialToDate(s).month));
  r.set("DAY", d1((s) => serialToDate(s).day));
  r.set("HOUR", d1((s) => Math.floor(Math.round((s % 1) * 86400) / 3600) % 24));
  r.set("MINUTE", d1((s) => Math.floor(Math.round((s % 1) * 86400) / 60) % 60));
  r.set("SECOND", d1((s) => Math.round((s % 1) * 86400) % 60));
  r.set("TODAY", eager(0, 0, (_a, call) => Math.floor(call.ctx.now())));
  r.set("NOW", eager(0, 0, (_a, call) => call.ctx.now()));
  r.set("EDATE", scalar(2, 2, (a, b) => {
    const s = toNumber(a);
    const m = toNumber(b);
    if (isError(s)) return s;
    if (isError(m)) return m;
    return addMonths(Math.floor(s), Math.trunc(m));
  }));
  r.set("EOMONTH", scalar(2, 2, (a, b) => {
    const s = toNumber(a);
    const m = toNumber(b);
    if (isError(s)) return s;
    if (isError(m)) return m;
    const { year, month } = serialToDate(s);
    return endOfMonth(year, month + Math.trunc(m));
  }));
  r.set("DAYS", scalar(2, 2, (a, b) => {
    const e = toNumber(a);
    const s = toNumber(b);
    if (isError(e)) return e;
    if (isError(s)) return s;
    return Math.floor(e) - Math.floor(s);
  }));
  r.set("WEEKDAY", scalar(1, 2, (a, t) => {
    const s = toNumber(a);
    const type = t === undefined || t === null ? 1 : toNumber(t);
    if (isError(s)) return s;
    if (isError(type)) return type;
    const d = dow(s); // 0 = Sunday
    if (type === 1 || type === 17) return d + 1;
    if (type === 2 || type === 11) return ((d + 6) % 7) + 1;
    if (type === 3) return (d + 6) % 7;
    if (type >= 12 && type <= 16) return ((d - (type - 10) + 7) % 7) + 1;
    return ERR.NUM;
  }));
  r.set("DATEDIF", scalar(3, 3, (a, b, u) => {
    const s = toNumber(a);
    const e = toNumber(b);
    if (isError(s)) return s;
    if (isError(e)) return e;
    if (s > e) return ERR.NUM;
    const unit = String(u ?? "").toUpperCase();
    const x = serialToDate(s);
    const y = serialToDate(e);
    let months = (y.year - x.year) * 12 + (y.month - x.month);
    if (y.day < x.day) months--;
    switch (unit) {
      case "D":
        return Math.floor(e) - Math.floor(s);
      case "M":
        return months;
      case "Y":
        return Math.floor(months / 12);
      case "YM":
        return months % 12;
      case "MD": {
        if (y.day >= x.day) return y.day - x.day;
        const prevMonthEnd = serialToDate(dateToSerial(y.year, y.month, 1) - 1).day;
        return prevMonthEnd - x.day + y.day < 0 ? 0 : prevMonthEnd - x.day + y.day;
      }
      case "YD": {
        let start = dateToSerial(y.year, x.month, x.day);
        if (start > Math.floor(e)) start = dateToSerial(y.year - 1, x.month, x.day);
        return Math.floor(e) - start;
      }
      default:
        return ERR.NUM;
    }
  }));
  r.set("NETWORKDAYS", eager(2, 3, (args) => {
    const s = num(args[0] as Value);
    const e = num(args[1] as Value);
    if (isError(s)) return s;
    if (isError(e)) return e;
    const hol = holidays(args[2]);
    if (!(hol instanceof Set)) return hol;
    const [a, b, sign] = s <= e ? [Math.floor(s), Math.floor(e), 1] : [Math.floor(e), Math.floor(s), -1];
    let n = 0;
    for (let d = a; d <= b; d++) if (dow(d) !== 0 && dow(d) !== 6 && !hol.has(d)) n++;
    return sign * n;
  }));
  r.set("WORKDAY", eager(2, 3, (args) => {
    const s = num(args[0] as Value);
    const days = num(args[1] as Value);
    if (isError(s)) return s;
    if (isError(days)) return days;
    const hol = holidays(args[2]);
    if (!(hol instanceof Set)) return hol;
    let d = Math.floor(s);
    let left = Math.trunc(days);
    const step = left >= 0 ? 1 : -1;
    while (left !== 0) {
      d += step;
      if (dow(d) !== 0 && dow(d) !== 6 && !hol.has(d)) left -= step;
    }
    return d;
  }));
  r.set("YEARFRAC", scalar(2, 3, (a, b, basisArg) => {
    let s = toNumber(a);
    let e = toNumber(b);
    const basis = basisArg === undefined || basisArg === null ? 0 : toNumber(basisArg);
    if (isError(s)) return s;
    if (isError(e)) return e;
    if (isError(basis)) return basis;
    if (s > e) [s, e] = [e, s];
    const x = serialToDate(s);
    const y = serialToDate(e);
    switch (Math.trunc(basis)) {
      case 0: {
        // US 30/360 (NASD)
        let d1 = x.day;
        let d2 = y.day;
        const lastFeb = (d: { year: number; month: number; day: number }) => d.month === 2 && serialToDate(dateToSerial(d.year, 3, 1) - 1).day === d.day;
        if (lastFeb(x) && lastFeb(y)) d2 = 30;
        if (lastFeb(x)) d1 = 30;
        if (d2 === 31 && d1 >= 30) d2 = 30;
        if (d1 === 31) d1 = 30;
        return ((y.year - x.year) * 360 + (y.month - x.month) * 30 + (d2 - d1)) / 360;
      }
      case 2:
        return (Math.floor(e) - Math.floor(s)) / 360;
      case 3:
        return (Math.floor(e) - Math.floor(s)) / 365;
      case 4: {
        const d1 = Math.min(x.day, 30);
        const d2 = Math.min(y.day, 30);
        return ((y.year - x.year) * 360 + (y.month - x.month) * 30 + (d2 - d1)) / 360;
      }
      case 1: {
        // Actual/actual
        const days = Math.floor(e) - Math.floor(s);
        if (x.year === y.year) return days / (isLeap(x.year) ? 366 : 365);
        const within = y.year === x.year + 1 && (y.month < x.month || (y.month === x.month && y.day <= x.day));
        if (within) {
          const leapIn = (isLeap(x.year) && s <= dateToSerial(x.year, 2, 29)) || (isLeap(y.year) && e >= dateToSerial(y.year, 2, 29));
          return days / (leapIn ? 366 : 365);
        }
        let total = 0;
        for (let yr = x.year; yr <= y.year; yr++) total += isLeap(yr) ? 366 : 365;
        return days / (total / (y.year - x.year + 1));
      }
      default:
        return ERR.NUM;
    }
  }));
}

/** True when `y` is a Gregorian leap year. */
const isLeap = (y: number) => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
