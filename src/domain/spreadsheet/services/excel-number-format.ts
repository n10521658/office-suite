/** Renders numbers with Excel number format codes. Unsupported codes fall back to General. */

const MONTHS = [
  "January", "February", "March", "April", "May", "June",
  "July", "August", "September", "October", "November", "December",
];
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const MAX_DATE_SERIAL = 2958466; // 9999-12-31, plus one
const MAX_DECIMALS = 30;

/** Formats that a file may use by number without defining them. */
export const BUILTIN_NUMBER_FORMATS: Record<number, string> = {
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
  5: '"$"#,##0;\\-"$"#,##0',
  6: '"$"#,##0;[Red]\\-"$"#,##0',
  7: '"$"#,##0.00;\\-"$"#,##0.00',
  8: '"$"#,##0.00;[Red]\\-"$"#,##0.00',
  9: "0%",
  10: "0.00%",
  11: "0.00E+00",
  15: "d-mmm-yy",
  16: "d-mmm",
  17: "mmm-yy",
  18: "h:mm AM/PM",
  19: "h:mm:ss AM/PM",
  20: "h:mm",
  21: "h:mm:ss",
  37: "#,##0;(#,##0)",
  38: "#,##0;[Red](#,##0)",
  39: "#,##0.00;(#,##0.00)",
  40: "#,##0.00;[Red](#,##0.00)",
  41: '#,##0;-#,##0;"-"',
  42: '"$"#,##0;-"$"#,##0;"$-"',
  43: '#,##0.00;-#,##0.00;"-"',
  44: '"$"#,##0.00;-"$"#,##0.00;"$-"',
  45: "mm:ss",
  46: "[h]:mm:ss",
  47: "mm:ss.0",
  48: "##0.0E+0",
};

interface Token {
  kind: "literal" | "code";
  text: string;
}

export function formatGeneral(value: number): string {
  return String(Number(value.toPrecision(11)));
}

export function formatExcelNumber(value: number, code: string | undefined, date1904 = false): string {
  if (!Number.isFinite(value) || !code || /general/i.test(code)) return formatGeneral(value);

  const sections = splitSections(code);
  let section = sections[0];
  let shown = value;
  if (value < 0 && sections.length > 1) {
    section = sections[1];
    shown = -value;
  } else if (value === 0 && sections.length > 2) {
    section = sections[2];
  }

  const tokens = tokenize(section);
  if (!tokens) return formatGeneral(value);
  const isDate = tokens.some((t) => t.kind === "code" && /^(y|m|d|h|s|\[|am\/pm|a\/p)/i.test(t.text));
  const text = isDate ? formatDate(value, tokens, date1904) : formatDecimal(shown, tokens);
  return text ?? formatGeneral(value);
}

function splitSections(code: string): string[] {
  const sections = [""];
  let quoted = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (!quoted && (ch === "\\" || ch === "_" || ch === "*")) {
      sections[sections.length - 1] += ch + (code[++i] ?? "");
      continue;
    }
    if (ch === '"') quoted = !quoted;
    if (ch === ";" && !quoted) sections.push("");
    else sections[sections.length - 1] += ch;
  }
  return sections;
}

/** Returns null when the section uses something this formatter does not support. */
function tokenize(section: string): Token[] | null {
  const tokens: Token[] = [];
  const pattern =
    /"([^"]*)"|\\(.)|_(.)|\*(.)|\[(h+|m+|s+)\]|\[\$([^\]-]*)[^\]]*\]|\[([^\]]*)\]|(am\/pm|a\/p)|(y+|m+|d+|h+|s+)|(e[+-]0+)|([0#?][0#?,]*(?:\.[0#?]*)?,*|\.[0#?]+)|([\s\S])/gi;
  for (const m of section.matchAll(pattern)) {
    if (m[1] !== undefined) tokens.push({ kind: "literal", text: m[1] });
    else if (m[2] !== undefined) tokens.push({ kind: "literal", text: m[2] });
    else if (m[3] !== undefined) tokens.push({ kind: "literal", text: " " });
    else if (m[4] !== undefined) continue;
    else if (m[5] !== undefined) tokens.push({ kind: "code", text: `[${m[5].toLowerCase()}` });
    else if (m[6] !== undefined) tokens.push({ kind: "literal", text: m[6] });
    else if (m[7] !== undefined) {
      if (/^[<>=]/.test(m[7])) return null; // conditional section; colours are ignored
    } else if (m[12] !== undefined) {
      if (m[12] === "@" || /[a-z]/i.test(m[12])) return null;
      tokens.push(m[12] === "%" ? { kind: "code", text: "%" } : { kind: "literal", text: m[12] });
    } else tokens.push({ kind: "code", text: m[0].toLowerCase() });
  }
  return tokens;
}

function formatDecimal(value: number, tokens: Token[]): string | null {
  const codes = tokens.filter((t) => t.kind === "code");
  const digits = codes.filter((t) => /^[0#?.]/.test(t.text));
  const exponent = codes.find((t) => t.text.startsWith("e"));
  if (digits.length > 1) return null; // fractions and patterns such as 000-0000
  if (!digits.length) return exponent ? null : tokens.map((t) => t.text).join("");

  const [, body, scale] = /^(.*?)(,*)$/.exec(digits[0].text)!;
  const [whole, fraction = ""] = body.split(".");
  const percents = codes.filter((t) => t.text === "%").length;
  const maxDecimals = Math.min(fraction.length, MAX_DECIMALS);
  const minDecimals = Math.min(fraction.lastIndexOf("0") + 1, MAX_DECIMALS);

  let amount = Math.abs(value) * 100 ** percents;
  amount /= 1000 ** scale.length;
  let power = 0;
  if (exponent) {
    if (whole.length > 1) return null; // engineering notation
    [amount, power] = amount.toExponential(maxDecimals).split("e").map(Number);
  }

  // The nudge rounds halves up as Excel does: 1.005 is stored slightly below 1.005.
  let [int, dec = ""] = (amount * (1 + 2 * Number.EPSILON)).toFixed(maxDecimals).split(".");
  while (dec.length > minDecimals && dec.endsWith("0")) dec = dec.slice(0, -1);
  const minWhole = whole.replace(/[^0]/g, "").length;
  if (int === "0" && minWhole === 0) int = "";
  int = int.padStart(minWhole, "0");
  if (whole.includes(",")) int = int.replace(/\B(?=(\d{3})+$)/g, ",");
  const number = int + (dec || fraction === "" ? (dec ? `.${dec}` : "") : ".");

  const sign = value < 0 && /[1-9]/.test(number) ? "-" : "";
  return (
    sign +
    tokens
      .map((t) => {
        if (t === digits[0]) return number;
        if (t !== exponent) return t.text;
        const powerSign = power < 0 ? "-" : t.text[1] === "+" ? "+" : "";
        return `E${powerSign}${String(Math.abs(power)).padStart(t.text.length - 2, "0")}`;
      })
      .join("")
  );
}

/** Convert a serial to a UTC date, so the result does not depend on the local time zone. */
function serialToDate(serial: number, date1904: boolean): Date {
  let days = date1904 ? serial + 1462 : serial;
  // Excel counts a 29 February 1900 that never existed.
  if (days < 60) days += 1;
  return new Date(Date.UTC(1899, 11, 30) + Math.round(days * 86400000));
}

function formatDate(serial: number, tokens: Token[], date1904: boolean): string | null {
  if (serial < 0 || serial >= MAX_DATE_SERIAL) return null;

  const codes = tokens.filter((t) => t.kind === "code");
  const decimals = codes.find((t) => /^\.0+$/.test(t.text))?.text.length ?? 1;
  const step = 86400 * 10 ** Math.min(decimals - 1, 3);
  const rounded = Math.round(serial * step) / step;
  const date = serialToDate(rounded, date1904);
  const seconds = Math.round(rounded * 86400);
  const twelveHour = codes.some((t) => t.text === "am/pm" || t.text === "a/p");
  const hours = date.getUTCHours();
  const pad = (n: number, width: number) => String(n).padStart(width, "0");

  let out = "";
  for (const token of tokens) {
    if (token.kind === "literal") {
      out += token.text;
      continue;
    }
    const text = token.text;
    const at = codes.indexOf(token);
    if (text.startsWith("[")) {
      const unit = text[1] === "h" ? 3600 : text[1] === "m" ? 60 : 1;
      out += pad(Math.floor(seconds / unit), text.length - 1);
    } else if (text === "am/pm") out += hours < 12 ? "AM" : "PM";
    else if (text === "a/p") out += hours < 12 ? "A" : "P";
    else if (text[0] === "y") {
      const year = date.getUTCFullYear();
      out += text.length <= 2 ? pad(year % 100, 2) : String(year);
    } else if (text[0] === "d") {
      const day = DAYS[date.getUTCDay()];
      out += text.length <= 2 ? pad(date.getUTCDate(), text.length) : text.length === 3 ? day.slice(0, 3) : day;
    } else if (text[0] === "h") {
      out += pad(twelveHour ? hours % 12 || 12 : hours, Math.min(text.length, 2));
    } else if (text[0] === "s") out += pad(date.getUTCSeconds(), Math.min(text.length, 2));
    else if (text[0] === "m") {
      // "m" means minutes after an hour or before a second, otherwise months.
      if (/^\[?h/.test(codes[at - 1]?.text ?? "") || /^\[?s/.test(codes[at + 1]?.text ?? "")) {
        out += pad(date.getUTCMinutes(), Math.min(text.length, 2));
      } else {
        const month = MONTHS[date.getUTCMonth()];
        if (text.length <= 2) out += pad(date.getUTCMonth() + 1, text.length);
        else out += text.length === 3 ? month.slice(0, 3) : text.length === 5 ? month[0] : month;
      }
    } else if (/^\.0+$/.test(text)) {
      out += `.${pad(date.getUTCMilliseconds(), 3).slice(0, text.length - 1)}`;
    } else return null;
  }
  return out;
}

/** Format 14, the short date, follows the reader's own locale. */
export function formatShortDate(serial: number, date1904: boolean, withTime: boolean): string {
  if (serial < 0 || serial >= MAX_DATE_SERIAL) return formatGeneral(serial);
  const day = serialToDate(serial, date1904).toLocaleDateString(undefined, { timeZone: "UTC" });
  return withTime ? `${day} ${formatExcelNumber(serial, "h:mm", date1904)}` : day;
}
