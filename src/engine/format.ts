/**
 * Excel number formats ("#,##0.00", "0%", "dd/mm/yyyy", "[$€-40C] #,##0", …).
 *
 * Used by the TEXT() function and to display results the way the workbook
 * author formatted them. Covers sections (positive;negative;zero;text), literals,
 * thousands separators and scaling, percent, scientific notation, dates and times.
 * @packageDocumentation
 */
import { formatGeneral, serialToDate } from "./values.js";

/** Separators and month/day names used for output. */
export interface Locale {
  decimal: string;
  thousands: string;
  months: string[];
  days: string[];
}

/** English (United States) output — what Excel's TEXT() returns in an en-US setup. */
export const EN: Locale = {
  decimal: ".",
  thousands: ",",
  months: ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
  days: ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"],
};

/** French output, for display in French interfaces. */
export const FR: Locale = {
  decimal: ",",
  thousands: " ",
  months: ["janvier", "février", "mars", "avril", "mai", "juin", "juillet", "août", "septembre", "octobre", "novembre", "décembre"],
  days: ["dimanche", "lundi", "mardi", "mercredi", "jeudi", "vendredi", "samedi"],
};

/** Split a format code into its `;` sections, ignoring `;` inside quotes. */
function sections(code: string): string[] {
  const out: string[] = [];
  let cur = "";
  let quoted = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i] as string;
    if (ch === '"') quoted = !quoted;
    if (ch === "\\" && i + 1 < code.length) {
      cur += ch + code[++i];
      continue;
    }
    if (ch === ";" && !quoted) {
      out.push(cur);
      cur = "";
    } else cur += ch;
  }
  out.push(cur);
  return out;
}

/** Strip colour/condition tags and turn [$€-40C] into its currency symbol. */
function cleanSection(s: string): string {
  return s.replace(/\[\$([^\]-]*)(?:-[0-9A-Fa-f]+)?\]/g, (_, sym: string) => (sym ? `"${sym}"` : "")).replace(/\[(?!h\]|hh\]|m\]|mm\]|s\]|ss\])[^\]]*\]/gi, "");
}

/** True when a (cleaned) section formats dates or times. */
export function isDateFormat(code: string): boolean {
  const bare = cleanSection(sections(code)[0] ?? "").replace(/"[^"]*"|\\./g, "").toLowerCase();
  return /[dy]|h|s|(^|[^0#?])m/.test(bare) && !/[0#?]/.test(bare.replace(/s|\.0+/g, ""));
}

/** True when the format shows a percentage. */
export function isPercentFormat(code: string): boolean {
  return cleanSection(sections(code)[0] ?? "").replace(/"[^"]*"|\\./g, "").includes("%");
}

/**
 * Format a number with an Excel format code.
 * @param n - The value (dates are serial numbers).
 * @param code - Excel format code; "General" or empty uses the General format.
 * @param locale - Separators and names for the output (English by default, like TEXT()).
 */
export function formatNumber(n: number, code: string, locale: Locale = EN): string {
  if (!code || /^general$/i.test(code)) return localizeGeneral(n, locale);
  const secs = sections(code);
  let sec = secs[0] as string;
  let value = n;
  if (n < 0 && secs.length > 1) {
    sec = secs[1] as string;
    value = -n; // the negative section supplies its own sign or parentheses
  } else if (n === 0 && secs.length > 2) sec = secs[2] as string;
  sec = cleanSection(sec);
  if (/^general$/i.test(sec.trim())) return (n < 0 && secs.length > 1 ? "-" : "") + localizeGeneral(value, locale);
  if (sec.trim() === "@") return localizeGeneral(n, locale);
  if (isDateFormat(sec)) return formatDate(value, sec, locale);
  return formatDigits(value, sec, locale);
}

/** Format a number as Excel's General format, using the locale's decimal separator. */
function localizeGeneral(n: number, locale: Locale): string {
  const s = formatGeneral(n);
  return locale.decimal === "." ? s : s.replace(".", locale.decimal);
}

/** Numeric (non-date) section. */
function formatDigits(n: number, sec: string, locale: Locale): string {
  // Tokenize into literals and the numeric pattern.
  const parts: { lit?: string; pat?: string }[] = [];
  let pat = "";
  const flush = () => {
    if (pat) parts.push({ pat });
    pat = "";
  };
  for (let i = 0; i < sec.length; i++) {
    const ch = sec[i] as string;
    if (ch === '"') {
      const j = sec.indexOf('"', i + 1);
      flush();
      parts.push({ lit: sec.slice(i + 1, j < 0 ? sec.length : j) });
      i = j < 0 ? sec.length : j;
    } else if (ch === "\\") {
      flush();
      parts.push({ lit: sec[++i] ?? "" });
    } else if (ch === "_") {
      flush();
      parts.push({ lit: " " });
      i++; // skip the character whose width is reserved
    } else if (ch === "*") {
      i++; // fill character: ignored
    } else if ("0#?.,%Ee+-".includes(ch) && !(("+-".includes(ch)) && !/E$/i.test(pat))) {
      pat += ch;
    } else {
      flush();
      parts.push({ lit: ch });
    }
  }
  flush();

  const fullPattern = parts.map((p) => p.pat ?? "").join("");
  let v = n;
  if (fullPattern.includes("%")) v *= 100 ** (fullPattern.match(/%/g) as string[]).length;
  const numericParts = parts.filter((p) => p.pat);
  if (numericParts.length === 0) return parts.map((p) => p.lit).join("");
  const main = (numericParts[0] as { pat: string }).pat.replace(/%/g, "");

  let rendered: string;
  const sci = /E[+-]/i.exec(main);
  if (sci) {
    const [mant, expPat] = [main.slice(0, sci.index), main.slice(sci.index + 2)];
    const decimals = (mant.split(".")[1] ?? "").replace(/[^0#?]/g, "").length;
    const [m, e] = v.toExponential(decimals).split("e") as [string, string];
    const exp = Number(e);
    rendered = `${m.replace(".", locale.decimal)}E${exp < 0 ? "-" : "+"}${String(Math.abs(exp)).padStart(expPat.length, "0")}`;
  } else {
    // Trailing commas scale by 1000 each.
    const trailing = /,+$/.exec(main.replace(/[.0#?]+$/, (m) => m))?.[0].length ?? 0;
    const core = trailing ? main.slice(0, -trailing) : main;
    v /= 1000 ** trailing;
    const [intPat, decPat = ""] = core.split(".") as [string, string?];
    const decimals = decPat.replace(/[^0#?]/g, "");
    const fixed = roundTo(Math.abs(v), decimals.length);
    let [ip, dp = ""] = fixed.split(".") as [string, string?];
    // Optional decimals (#) drop trailing zeros.
    const required = (decimals.match(/0/g) ?? []).length;
    while (dp.length > required && dp.endsWith("0")) dp = dp.slice(0, -1);
    const minInt = (intPat.replace(/,/g, "").match(/0/g) ?? []).length;
    if (ip === "0" && minInt === 0) ip = "";
    ip = ip.padStart(minInt, "0");
    if (intPat.includes(",")) ip = ip.replace(/\B(?=(\d{3})+(?!\d))/g, locale.thousands);
    rendered = ip + (dp || decPat.includes("0") ? locale.decimal + dp : decPat ? (dp ? locale.decimal + dp : "") : "");
    if (dp === "" && core.endsWith(".")) rendered = ip + locale.decimal;
  }
  const sign = n < 0 && v !== 0 && !/^-?0[.,]?0*$/.test(rendered) ? "-" : "";
  let usedMain = false;
  return (
    sign +
    parts
      .map((p) => {
        if (p.lit !== undefined) return p.lit;
        if (!usedMain) {
          usedMain = true;
          return rendered + "%".repeat((p.pat?.match(/%/g) ?? []).length);
        }
        return "%".repeat((p.pat?.match(/%/g) ?? []).length);
      })
      .join("")
  );
}

/** Round half away from zero to `d` decimals and return a plain decimal string. */
function roundTo(x: number, d: number): string {
  const p = 10 ** d;
  const r = Math.round(Number((x * p).toPrecision(15))) / p;
  return r.toFixed(d);
}

/** Date/time section. */
function formatDate(serial: number, sec: string, locale: Locale): string {
  const { year, month, day } = serialToDate(serial);
  let secs = Math.round((serial - Math.floor(serial)) * 86400);
  if (secs >= 86400) secs = 86399;
  const H = Math.floor(secs / 3600);
  const M = Math.floor((secs % 3600) / 60);
  const S = secs % 60;
  const ampm = /AM\/PM|A\/P/i.test(sec);
  const weekday = (Math.floor(serial) + 6) % 7; // serial 1 (1900-01-01) was a Sunday in Excel's calendar
  const pad = (x: number, w = 2) => String(x).padStart(w, "0");

  const tokens = sec.match(/"[^"]*"|\\.|\[h+\]|\[m+\]|\[s+\]|yyyy|yy|y+|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM\/PM|A\/P|\.0+|./gi) ?? [];
  const out: string[] = [];
  tokens.forEach((tok, i) => {
    const t = tok.toLowerCase();
    const prev = tokens.slice(0, i).reverse().find((x) => /^[hs]|^\[/i.test(x) || /^[dmy]/i.test(x));
    const next = tokens.slice(i + 1).find((x) => /^[hsdmy]|^\[/i.test(x));
    const isMinute = (t === "m" || t === "mm") && ((prev && /^h|^\[h/i.test(prev)) || (next && /^s|^\[s/i.test(next)));
    if (tok.startsWith('"')) out.push(tok.slice(1, -1));
    else if (tok.startsWith("\\")) out.push(tok.slice(1));
    else if (t === "yyyy" || (t.startsWith("y") && t.length > 2)) out.push(String(year));
    else if (t === "yy" || t === "y") out.push(pad(year % 100));
    else if (isMinute) out.push(t === "mm" ? pad(M) : String(M));
    else if (t === "mmmmm") out.push((locale.months[month - 1] as string)[0] as string);
    else if (t === "mmmm") out.push(locale.months[month - 1] as string);
    else if (t === "mmm") out.push((locale.months[month - 1] as string).slice(0, 3));
    else if (t === "mm") out.push(pad(month));
    else if (t === "m") out.push(String(month));
    else if (t === "dddd") out.push(locale.days[weekday] as string);
    else if (t === "ddd") out.push((locale.days[weekday] as string).slice(0, 3));
    else if (t === "dd") out.push(pad(day));
    else if (t === "d") out.push(String(day));
    else if (t === "hh" || t === "h") {
      const h = ampm ? ((H + 11) % 12) + 1 : H;
      out.push(t === "hh" ? pad(h) : String(h));
    } else if (t === "ss") out.push(pad(S));
    else if (t === "s") out.push(String(S));
    else if (/^\[h+\]$/.test(t)) out.push(String(Math.floor(serial * 24)));
    else if (/^\[m+\]$/.test(t)) out.push(String(Math.floor(serial * 1440)));
    else if (/^\[s+\]$/.test(t)) out.push(String(Math.round(serial * 86400)));
    else if (t === "am/pm") out.push(H < 12 ? "AM" : "PM");
    else if (t === "a/p") out.push(H < 12 ? "A" : "P");
    else if (t.startsWith(".0")) out.push(locale.decimal + "0".repeat(t.length - 1));
    else out.push(tok);
  });
  return out.join("");
}
