/*
 * Numeric and date literals: exact values and VBE canonical spellings.
 * Ported from pyPrettyVBA (src/pyprettyvba/literals.py).
 */

import { isAsciiAlpha, isAsciiDigit, stripWsc, WSC_CHARS } from "./chars.js";

export type NumericLiteralType = "Integer" | "Long" | "LongLong" | "Single" | "Double" | "Currency";

export interface NumberValue {
  readonly type: NumericLiteralType;
  /**
   * Exact canonical representation:
   * - Integer/Long/LongLong: bigint
   * - Currency: scaled integer bigint in ten-thousandths (value * 10000)
   * - Single/Double: IEEE-754 number
   */
  readonly value: bigint | number;
}

export function sameNumberValue(a: NumberValue | null, b: NumberValue | null): boolean {
  if (a === null || b === null) {
    return a === b;
  }
  return a.type === b.type && a.value === b.value;
}

const INT_MAX = 32767n;
const LONG_MAX = 2147483647n;
const LONGLONG_MAX = 9223372036854775807n;
const U16_MAX = 0xffffn;
const U16_MOD = 0x10000n;
const U32_MAX = 0xffffffffn;
const U32_MOD = 0x100000000n;
const U64_MAX = 0xffffffffffffffffn;
const U64_MOD = 1n << 64n;
const DOUBLE_LIMIT = 1n << 1024n;

const CURRENCY_MAX_SCALED = 9223372036854775807n; // 922337203685477.5807 * 10000

function isAllAsciiDigits(s: string): boolean {
  if (s.length === 0) return false;
  for (let i = 0; i < s.length; i++) {
    if (!isAsciiDigit(s[i]!)) return false;
  }
  return true;
}

function parseRadixBigInt(digits: string, radix: 8 | 16): bigint | null {
  if (digits.length === 0) return null;
  if (radix === 16) {
    if (!/^[0-9A-Fa-f]+$/.test(digits)) return null;
    return BigInt("0x" + digits);
  }
  if (!/^[0-7]+$/.test(digits)) return null;
  return BigInt("0o" + digits);
}

function radixValue(n: bigint, suffix: string): NumberValue | null {
  if (suffix === "^") {
    if (n <= U64_MAX) {
      return { type: "LongLong", value: n > LONGLONG_MAX ? n - U64_MOD : n };
    }
    return null;
  }
  if (n <= U16_MAX && (suffix === "" || suffix === "%")) {
    return { type: "Integer", value: n > INT_MAX ? n - U16_MOD : n };
  }
  if (suffix === "%") {
    return null;
  }
  if (n <= U32_MAX) {
    return { type: "Long", value: n > LONG_MAX ? n - U32_MOD : n };
  }
  return null;
}

function defaultIntegerType(n: bigint): NumericLiteralType {
  if (n <= INT_MAX) return "Integer";
  if (n <= LONG_MAX) return "Long";
  return "Double";
}

function integerValue(text: string): NumberValue | null {
  const last = text[text.length - 1] ?? "";
  const suffix = text.length > 1 && (last === "%" || last === "&" || last === "^") ? last : "";
  const body = suffix ? text.slice(0, -1) : text;
  if (body.startsWith("&")) {
    const radixChar = (body[1] ?? "").toLowerCase();
    let digits: string;
    let radix: 8 | 16;
    if (radixChar === "h") {
      digits = body.slice(2);
      radix = 16;
    } else if (radixChar === "o") {
      digits = body.slice(2);
      radix = 8;
    } else {
      digits = body.slice(1);
      radix = 8;
    }
    const n = parseRadixBigInt(digits, radix);
    if (n === null) return null;
    return radixValue(n, suffix);
  }
  if (!isAllAsciiDigits(body)) return null;
  const significant = body.replace(/^0+/, "") || "0";
  if (significant.length > 310) return null;
  const n = BigInt(significant);
  if (suffix === "%") {
    return n <= INT_MAX ? { type: "Integer", value: n } : null;
  }
  if (suffix === "&") {
    return n <= LONG_MAX ? { type: "Long", value: n } : null;
  }
  if (suffix === "^") {
    return n <= LONGLONG_MAX ? { type: "LongLong", value: n } : null;
  }
  if (n <= INT_MAX) return { type: "Integer", value: n };
  if (n <= LONG_MAX) return { type: "Long", value: n };
  if (n < DOUBLE_LIMIT) {
    const asDouble = Number(significant);
    return Number.isFinite(asDouble) ? { type: "Double", value: asDouble } : null;
  }
  return null;
}

const FLOAT_RE =
  /^(?<int>[0-9]*)(?:\.(?<frac>[0-9]*))?(?:[DdEe](?<exp>[+-]?[0-9]+))?(?<suffix>[!#@]?)$/;

interface ParsedDecimal {
  readonly mantissa: bigint;
  readonly exp10: number;
  readonly suffix: string;
  readonly normalizedStr: string;
}

function parseFloatDecimal(text: string): ParsedDecimal | null {
  const m = FLOAT_RE.exec(text);
  if (!m || !m.groups) return null;
  const intPart = m.groups.int ?? "";
  const fracPart = m.groups.frac ?? "";
  if (!intPart && !fracPart) return null;
  const expText = m.groups.exp ?? "0";
  if (expText.replace(/^[+-]/, "").length > 9) return null;
  const exp = Number.parseInt(expText, 10);
  if (!Number.isFinite(exp)) return null;
  const rawDigits = (intPart || "0") + fracPart;
  const trimmedDigits = rawDigits.replace(/^0+/, "") || "0";
  const mantissa = BigInt(trimmedDigits);
  const exp10 = exp - fracPart.length;
  const normalizedStr = `${intPart || "0"}.${fracPart || "0"}e${exp}`;
  return { mantissa, exp10, suffix: m.groups.suffix ?? "", normalizedStr };
}

function pow10BigInt(n: number): bigint {
  return 10n ** BigInt(n);
}

/** Round `num / den` (both > 0) to nearest integer with half-to-even ties. */
function divRoundHalfEven(num: bigint, den: bigint): bigint {
  const q = num / den;
  const r = num % den;
  const twiceR = r * 2n;
  if (twiceR > den || (twiceR === den && (q & 1n) === 1n)) {
    return q + 1n;
  }
  return q;
}

function bigIntBitLength(n: bigint): number {
  if (n === 0n) return 0;
  return n.toString(2).length;
}

/**
 * Exact decimal `mantissa * 10^exp10` rounded to nearest IEEE-754 binary32 (Single),
 * ties to even. Avoids double-rounding through float64.
 */
function roundExactDecimalToSingle(mantissa: bigint, exp10: number): number | null {
  if (mantissa === 0n) return 0;
  // Rough magnitude screen to avoid huge BigInt powers.
  const digits = mantissa.toString().length;
  const approxLog10 = digits - 1 + exp10;
  if (approxLog10 > 40) return null;
  if (approxLog10 < -50) return 0;

  let num: bigint;
  let den: bigint;
  if (exp10 >= 0) {
    num = mantissa * pow10BigInt(exp10);
    den = 1n;
  } else {
    num = mantissa;
    den = pow10BigInt(-exp10);
  }

  // Find e such that 2^e <= num/den < 2^(e+1).
  let e = bigIntBitLength(num) - bigIntBitLength(den);
  const cmpPow2 = (exp2: number): number => {
    if (exp2 >= 0) {
      const rhs = den << BigInt(exp2);
      return num < rhs ? -1 : num > rhs ? 1 : 0;
    }
    const lhs = num << BigInt(-exp2);
    return lhs < den ? -1 : lhs > den ? 1 : 0;
  };
  if (cmpPow2(e) < 0) {
    e -= 1;
  } else if (cmpPow2(e + 1) >= 0) {
    e += 1;
  }

  const quantumExp = Math.max(e - 23, -149);
  let scaledNum: bigint;
  let scaledDen: bigint;
  if (quantumExp >= 0) {
    scaledNum = num;
    scaledDen = den << BigInt(quantumExp);
  } else {
    scaledNum = num << BigInt(-quantumExp);
    scaledDen = den;
  }
  const q = divRoundHalfEven(scaledNum, scaledDen);
  // Check overflow: max finite Single is (2^24 - 1) * 2^104.
  const maxQAt104 = (1n << 24n) - 1n;
  if (quantumExp > 104 || (quantumExp === 104 && q > maxQAt104)) {
    return null;
  }
  // Exact representation in IEEE float64 -> Math.fround is lossless because q has <= 24 bits.
  const result = Math.fround(Number(q) * 2 ** quantumExp);
  return Number.isFinite(result) ? result : null;
}

function floatValue(text: string): NumberValue | null {
  const parsed = parseFloatDecimal(text);
  if (!parsed) return null;
  const { mantissa, exp10, suffix, normalizedStr } = parsed;
  if (suffix === "@") {
    if (mantissa === 0n) {
      return { type: "Currency", value: 0n };
    }
    const approxLog10 = mantissa.toString().length - 1 + exp10;
    if (approxLog10 >= 16) return null;
    // Scale by 10^4 (ten-thousandths) with half-to-even rounding.
    const shift = exp10 + 4;
    let scaled: bigint;
    if (shift >= 0) {
      scaled = mantissa * pow10BigInt(shift);
    } else if (-shift > mantissa.toString().length + 2) {
      scaled = 0n;
    } else {
      scaled = divRoundHalfEven(mantissa, pow10BigInt(-shift));
    }
    if (scaled > CURRENCY_MAX_SCALED) return null;
    return { type: "Currency", value: scaled };
  }
  if (suffix === "!") {
    const single = roundExactDecimalToSingle(mantissa, exp10);
    return single === null ? null : { type: "Single", value: single };
  }
  const val = Number(normalizedStr);
  if (!Number.isFinite(val)) return null;
  return { type: "Double", value: val };
}

function isIntegerText(text: string): boolean {
  const last = text[text.length - 1] ?? "";
  const body = last === "%" || last === "&" || last === "^" ? text.slice(0, -1) : text;
  return isAllAsciiDigits(body);
}

export function numberValue(text: string): NumberValue | null {
  if (!text) return null;
  const last = text[text.length - 1] ?? "";
  if (text.startsWith("&") || (last !== "!" && last !== "#" && last !== "@" && isIntegerText(text))) {
    return integerValue(text);
  }
  return floatValue(text);
}

function digitsSig(value: number, significant: number): [string, number] {
  if (value === 0) return ["0", 0];
  const formatted = value.toExponential(significant - 1);
  const [mantissa = "0", expText = "0"] = formatted.split("e");
  const digits = mantissa.replace(".", "").replace(/0+$/, "") || "0";
  return [digits, Number.parseInt(expText, 10)];
}

function fixedForm(digits: string, exp: number): string {
  if (exp >= 0) {
    const whole = digits.slice(0, exp + 1).padEnd(exp + 1, "0");
    const frac = digits.slice(exp + 1);
    return frac ? `${whole}.${frac}` : whole;
  }
  return `0.${"0".repeat(-exp - 1)}${digits}`;
}

function scientificForm(digits: string, exp: number): string {
  const mantissa = digits.length > 1 ? `${digits[0]}.${digits.slice(1)}` : digits;
  const sign = exp >= 0 ? "+" : "-";
  const absExp = String(Math.abs(exp)).padStart(2, "0");
  return `${mantissa}E${sign}${absExp}`;
}

function fitsFixed(digits: string, exp: number, precision: number): boolean {
  if (exp >= precision) return false;
  const decimals = Math.max(0, digits.length - exp - 1);
  return decimals <= precision;
}

function vbeDouble(value: number): string {
  const [digits, exp] = digitsSig(value, 15);
  if (digits === "0") return "0#";
  if (!fitsFixed(digits, exp, 15)) {
    return scientificForm(digits, exp);
  }
  const text = fixedForm(digits, exp);
  return text.includes(".") ? text : `${text}#`;
}

function vbeSingle(value: number): string {
  const [digits, exp] = digitsSig(value, 7);
  if (digits === "0") return "0!";
  if (!fitsFixed(digits, exp, 7)) {
    return `${scientificForm(digits, exp)}!`;
  }
  return `${fixedForm(digits, exp)}!`;
}

function vbeCurrency(scaled: bigint): string {
  const abs = scaled < 0n ? -scaled : scaled;
  const whole = abs / 10000n;
  const fracNum = abs % 10000n;
  if (fracNum === 0n) {
    return `${whole}@`;
  }
  const frac = fracNum.toString().padStart(4, "0").replace(/0+$/, "");
  return `${whole}.${frac}@`;
}

function canonicalRadix(text: string): string {
  const last = text[text.length - 1] ?? "";
  let suffix = last === "%" || last === "&" || last === "^" ? last : "";
  const body = suffix ? text.slice(0, -1) : text;
  const c1 = body[1] ?? "";
  let prefix: string;
  let digits: string;
  if (c1 === "h" || c1 === "H") {
    prefix = "&H";
    digits = body.slice(2);
  } else if (c1 === "o" || c1 === "O") {
    prefix = "&O";
    digits = body.slice(2);
  } else {
    prefix = "&O";
    digits = body.slice(1);
  }
  digits = digits.replace(/^0+/, "").toUpperCase() || "0";
  if (suffix && sameNumberValue(numberValue(prefix + digits), numberValue(text))) {
    suffix = "";
  }
  return prefix + digits + suffix;
}

export function canonicalNumber(text: string): string | null {
  const value = numberValue(text);
  if (!value) return null;
  if (text.startsWith("&")) {
    return canonicalRadix(text);
  }
  if (value.type === "Integer" || value.type === "Long" || value.type === "LongLong") {
    const last = text[text.length - 1] ?? "";
    let suffix = last === "%" || last === "&" || last === "^" ? last : "";
    const digits = (suffix ? text.slice(0, -1) : text).replace(/^0+/, "") || "0";
    if (suffix && value.type === defaultIntegerType(BigInt(digits))) {
      suffix = "";
    }
    return digits + suffix;
  }
  let candidate: string;
  if (value.type === "Currency") {
    candidate = vbeCurrency(value.value as bigint);
  } else if (value.type === "Single") {
    candidate = vbeSingle(value.value as number);
  } else {
    candidate = vbeDouble(value.value as number);
  }
  if (!sameNumberValue(numberValue(candidate), value)) {
    return null;
  }
  return candidate;
}

export function precisionLoss(text: string): string | null {
  const value = numberValue(text);
  if (!value || text.startsWith("&") || value.type === "Currency") {
    return null;
  }
  if (value.type === "Integer" || value.type === "Long" || value.type === "LongLong") {
    return null;
  }
  const num = value.value as number;
  const spelled = value.type === "Single" ? vbeSingle(num) : vbeDouble(num);
  return sameNumberValue(numberValue(spelled), value) ? null : spelled;
}

// --- Date literals (MS-VBAL 3.3.3) -----------------------------------------

const MONTHS: Readonly<Record<string, number>> = {
  january: 1,
  february: 2,
  march: 3,
  april: 4,
  may: 5,
  june: 6,
  july: 7,
  august: 8,
  september: 9,
  october: 10,
  november: 11,
  december: 12,
  jan: 1,
  feb: 2,
  mar: 3,
  apr: 4,
  jun: 6,
  jul: 7,
  aug: 8,
  sep: 9,
  oct: 10,
  nov: 11,
  dec: 12,
};

interface DatePart {
  readonly number: number | null;
  readonly month: number | null;
}

interface TimeValue {
  readonly hour: number;
  readonly minute: number;
  readonly second: number;
  readonly ampm: "" | "a" | "p";
}

export interface DateBody {
  readonly parts: readonly DatePart[];
  readonly time: TimeValue | null;
}

export interface DateValue {
  readonly year: number | null;
  readonly month: number | null;
  readonly day: number | null;
  readonly hour: number;
  readonly minute: number;
  readonly second: number;
}

class Cursor {
  pos = 0;
  constructor(readonly text: string) {}

  skipWsc(): number {
    const start = this.pos;
    while (this.pos < this.text.length && WSC_CHARS.has(this.text[this.pos]!)) {
      this.pos++;
    }
    return this.pos - start;
  }

  peek(): string {
    return this.pos < this.text.length ? this.text[this.pos]! : "";
  }

  number(): [number, number] | null {
    const start = this.pos;
    while (this.pos < this.text.length && isAsciiDigit(this.text[this.pos]!)) {
      this.pos++;
    }
    if (this.pos === start) return null;
    if (this.pos - start > 15) {
      this.pos = start;
      return null;
    }
    return [Number.parseInt(this.text.slice(start, this.pos), 10), this.pos - start];
  }

  word(): string {
    const start = this.pos;
    while (this.pos < this.text.length && isAsciiAlpha(this.text[this.pos]!)) {
      this.pos++;
    }
    return this.text.slice(start, this.pos);
  }

  get done(): boolean {
    return this.pos >= this.text.length;
  }
}

function datePart(text: string, pos: number): [DatePart, number] | null {
  const cursor = new Cursor(text);
  cursor.pos = pos;
  const num = cursor.number();
  if (num !== null) {
    return [{ number: num[0], month: null }, cursor.pos];
  }
  const word = cursor.word().toLowerCase();
  const month = MONTHS[word];
  if (month !== undefined) {
    return [{ number: null, month }, cursor.pos];
  }
  return null;
}

function dateSeparator(text: string, pos: number): number | null {
  const cursor = new Cursor(text);
  cursor.pos = pos;
  const spaces = cursor.skipWsc();
  const ch = cursor.peek();
  if (ch === "/" || ch === "-" || ch === ",") {
    cursor.pos++;
    cursor.skipWsc();
    return cursor.pos;
  }
  return spaces > 0 ? cursor.pos : null;
}

function* dateValues(text: string, pos: number): Iterable<[readonly DatePart[], number]> {
  const left = datePart(text, pos);
  if (!left) return;
  const sep1 = dateSeparator(text, left[1]);
  if (sep1 === null) return;
  const middle = datePart(text, sep1);
  if (!middle) return;
  const sep2 = dateSeparator(text, middle[1]);
  if (sep2 !== null) {
    const right = datePart(text, sep2);
    if (right) {
      yield [[left[0], middle[0], right[0]], right[1]];
    }
  }
  yield [[left[0], middle[0]], middle[1]];
}

function timeValue(text: string, pos: number): [TimeValue, number] | null {
  const cursor = new Cursor(text);
  cursor.pos = pos;
  const hour = cursor.number();
  if (!hour) return null;
  const afterHour = cursor.pos;
  let minute = 0;
  let second = 0;
  let hasMinute = false;
  cursor.skipWsc();
  if (cursor.peek() === ":" || cursor.peek() === ".") {
    cursor.pos++;
    cursor.skipWsc();
    const foundMin = cursor.number();
    if (!foundMin) return null;
    minute = foundMin[0];
    hasMinute = true;
    const mark = cursor.pos;
    cursor.skipWsc();
    if (cursor.peek() === ":" || cursor.peek() === ".") {
      cursor.pos++;
      cursor.skipWsc();
      const foundSec = cursor.number();
      if (!foundSec) return null;
      second = foundSec[0];
    } else {
      cursor.pos = mark;
    }
  } else {
    cursor.pos = afterHour;
  }
  const mark = cursor.pos;
  cursor.skipWsc();
  const word = cursor.word().toLowerCase();
  let ampm: "" | "a" | "p" = "";
  if (word === "am" || word === "a") {
    ampm = "a";
  } else if (word === "pm" || word === "p") {
    ampm = "p";
  } else {
    cursor.pos = mark;
    if (!hasMinute) return null;
  }
  return [{ hour: hour[0], minute, second, ampm }, cursor.pos];
}

function* dateReadings(body: string): Iterable<DateBody> {
  const cursor = new Cursor(body);
  cursor.skipWsc();
  const start = cursor.pos;
  for (const [parts, after] of dateValues(body, start)) {
    cursor.pos = after;
    const spaces = cursor.skipWsc();
    if (cursor.done) {
      yield { parts, time: null };
      continue;
    }
    if (spaces > 0) {
      const time = timeValue(body, cursor.pos);
      if (time) {
        cursor.pos = time[1];
        cursor.skipWsc();
        if (cursor.done) {
          yield { parts, time: time[0] };
        }
      }
    }
  }
  const time = timeValue(body, start);
  if (time) {
    cursor.pos = time[1];
    cursor.skipWsc();
    if (cursor.done) {
      yield { parts: [], time: time[0] };
    }
  }
}

export function parseDateBody(body: string): DateBody | null {
  if (stripWsc(body).length === 0) {
    return { parts: [], time: null };
  }
  for (const reading of dateReadings(body)) {
    return reading;
  }
  return null;
}

class MachineDependentError extends Error {}

function isValidGregorianDate(year: number, month: number, day: number): boolean {
  if (year < 1 || year > 9999 || month < 1 || month > 12 || day < 1 || day > 31) {
    return false;
  }
  const daysInMonth = [
    31,
    (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0 ? 29 : 28,
    31,
    30,
    31,
    30,
    31,
    31,
    30,
    31,
    30,
    31,
  ];
  return day <= daysInMonth[month - 1]!;
}

function checkYear(field: DatePart): number {
  const n = field.number!;
  if (n < 100) {
    throw new MachineDependentError();
  }
  return n;
}

function legalDay(month: number, day: number, yearField: DatePart): boolean {
  if (month < 1 || month > 12 || day < 1) return false;
  const yn = yearField.number!;
  const years = yn >= 100 ? [yn] : [1900 + yn, 2000 + yn];
  const verdicts = new Set<boolean>();
  for (const year of years) {
    verdicts.add(isValidGregorianDate(year, month, day));
  }
  if (verdicts.size > 1) {
    throw new MachineDependentError();
  }
  return verdicts.has(true);
}

function resolveThree(parts: readonly DatePart[]): [number, number, number] | null {
  const [left, middle, right] = parts as [DatePart, DatePart, DatePart];
  const names = parts.filter((p) => p.month !== null);
  if (names.length > 1) return null;
  if (names.length === 0) {
    const L = left.number!;
    const M = middle.number!;
    const R = right.number!;
    if (L >= 1 && L <= 12 && legalDay(L, M, right)) {
      return [checkYear(right), L, M];
    }
    if (M >= 1 && M <= 12 && legalDay(M, R, left)) {
      return [checkYear(left), M, R];
    }
    if (M >= 1 && M <= 12 && legalDay(M, L, right)) {
      return [checkYear(right), M, L];
    }
    return null;
  }
  const month = names[0]!.month!;
  const nums = parts.filter((p) => p.number !== null);
  if (nums.length !== 2) return null;
  const [n1, n2] = nums as [DatePart, DatePart];
  if (legalDay(month, n1.number!, n2)) {
    return [checkYear(n2), month, n1.number!];
  }
  if (legalDay(month, n2.number!, n1)) {
    return [checkYear(n1), month, n2.number!];
  }
  return null;
}

export function resolveDate(body: DateBody): DateValue | null {
  if (body.parts.length === 0 && body.time === null) {
    return null;
  }
  let hour = 0;
  let minute = 0;
  let second = 0;
  if (body.time !== null) {
    const t = body.time;
    if (t.hour < 0 || t.hour > 23 || t.minute < 0 || t.minute > 59 || t.second < 0 || t.second > 59) {
      return null;
    }
    hour = t.hour;
    if (t.ampm === "p" && hour < 12) hour += 12;
    else if (t.ampm === "a" && hour === 12) hour = 0;
    minute = t.minute;
    second = t.second;
  }
  if (body.parts.length === 0) {
    return { year: null, month: null, day: null, hour, minute, second };
  }
  if (body.parts.length === 2) {
    return null;
  }
  try {
    const found = resolveThree(body.parts);
    if (!found) return null;
    const [year, month, day] = found;
    return { year, month, day, hour, minute, second };
  } catch (err) {
    if (err instanceof MachineDependentError) return null;
    throw err;
  }
}

function dateLiteralValue(text: string): DateValue | null {
  if (text.length < 2 || !text.startsWith("#") || !text.endsWith("#")) {
    return null;
  }
  const body = parseDateBody(text.slice(1, -1));
  return body ? resolveDate(body) : null;
}

export function canonicalDate(text: string): string | null {
  const value = dateLiteralValue(text);
  if (!value) return null;
  const pieces: string[] = [];
  if (value.year !== null) {
    pieces.push(`${value.month}/${value.day}/${value.year}`);
  }
  const hasTime = value.hour !== 0 || value.minute !== 0 || value.second !== 0;
  if (hasTime || value.year === null) {
    const hour12 = value.hour % 12 || 12;
    const ampm = value.hour < 12 ? "AM" : "PM";
    const mm = String(value.minute).padStart(2, "0");
    const ss = String(value.second).padStart(2, "0");
    pieces.push(`${hour12}:${mm}:${ss} ${ampm}`);
  }
  return `#${pieces.join(" ")}#`;
}

export function dateIdentity(text: string): string {
  const value = dateLiteralValue(text);
  if (!value) return `raw:${text}`;
  return `date:${value.year ?? "none"}-${value.month ?? "none"}-${value.day ?? "none"}T${value.hour}:${value.minute}:${value.second}`;
}
