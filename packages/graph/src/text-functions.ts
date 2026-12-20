// Worksheet functions that take or return a single piece of text, and otherwise only plain numbers.
// Each name maps to its complete argument list in request body order, with the exact spelling of
// the service metadata, the arguments sent as text and the kind of result. The metadata leaves
// every argument and result untyped, so this typing is a local restriction. Every argument outside
// the text list is a finite number. The digits read by the number base functions travel as text,
// because they can hold letters. Each result stays within about five hundred characters for any
// accepted input, which keeps rept and substitute out. Functions whose answer depends on a
// character set, a byte width or a regional format, and functions that build a link, also stay out.
export type TextFunction = {
  readonly keys: readonly string[];
  readonly text: readonly string[];
  readonly result: "number" | "text" | "boolean";
};

const table: Record<string, TextFunction> = {
  arabic: { keys: ["text"], text: ["text"], result: "number" },
  base: { keys: ["number", "radix", "minLength"], text: [], result: "text" },
  bin2Dec: { keys: ["number"], text: ["number"], result: "number" },
  bin2Hex: { keys: ["number", "places"], text: ["number"], result: "text" },
  bin2Oct: { keys: ["number", "places"], text: ["number"], result: "text" },
  complex: { keys: ["realNum", "iNum", "suffix"], text: ["suffix"], result: "text" },
  convert: { keys: ["number", "fromUnit", "toUnit"], text: ["fromUnit", "toUnit"], result: "number" },
  dec2Bin: { keys: ["number", "places"], text: [], result: "text" },
  dec2Hex: { keys: ["number", "places"], text: [], result: "text" },
  dec2Oct: { keys: ["number", "places"], text: [], result: "text" },
  decimal: { keys: ["number", "radix"], text: ["number"], result: "number" },
  exact: { keys: ["text1", "text2"], text: ["text1", "text2"], result: "boolean" },
  find: { keys: ["findText", "withinText", "startNum"], text: ["findText", "withinText"], result: "number" },
  hex2Bin: { keys: ["number", "places"], text: ["number"], result: "text" },
  hex2Dec: { keys: ["number"], text: ["number"], result: "number" },
  hex2Oct: { keys: ["number", "places"], text: ["number"], result: "text" },
  imAbs: { keys: ["inumber"], text: ["inumber"], result: "number" },
  imaginary: { keys: ["inumber"], text: ["inumber"], result: "number" },
  imArgument: { keys: ["inumber"], text: ["inumber"], result: "number" },
  imConjugate: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imCos: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imCosh: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imCot: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imCsc: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imCsch: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imDiv: { keys: ["inumber1", "inumber2"], text: ["inumber1", "inumber2"], result: "text" },
  imExp: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imLn: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imLog10: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imLog2: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imPower: { keys: ["inumber", "number"], text: ["inumber"], result: "text" },
  imReal: { keys: ["inumber"], text: ["inumber"], result: "number" },
  imSec: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imSech: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imSin: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imSinh: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imSqrt: { keys: ["inumber"], text: ["inumber"], result: "text" },
  imSub: { keys: ["inumber1", "inumber2"], text: ["inumber1", "inumber2"], result: "text" },
  imTan: { keys: ["inumber"], text: ["inumber"], result: "text" },
  left: { keys: ["text", "numChars"], text: ["text"], result: "text" },
  len: { keys: ["text"], text: ["text"], result: "number" },
  lower: { keys: ["text"], text: ["text"], result: "text" },
  mid: { keys: ["text", "startNum", "numChars"], text: ["text"], result: "text" },
  numberValue: {
    keys: ["text", "decimalSeparator", "groupSeparator"], text: ["text", "decimalSeparator", "groupSeparator"],
    result: "number",
  },
  oct2Bin: { keys: ["number", "places"], text: ["number"], result: "text" },
  oct2Dec: { keys: ["number"], text: ["number"], result: "number" },
  oct2Hex: { keys: ["number", "places"], text: ["number"], result: "text" },
  proper: { keys: ["text"], text: ["text"], result: "text" },
  replace: { keys: ["oldText", "startNum", "numChars", "newText"], text: ["oldText", "newText"], result: "text" },
  right: { keys: ["text", "numChars"], text: ["text"], result: "text" },
  roman: { keys: ["number", "form"], text: [], result: "text" },
  trim: { keys: ["text"], text: ["text"], result: "text" },
  unicode: { keys: ["text"], text: ["text"], result: "number" },
  upper: { keys: ["text"], text: ["text"], result: "text" },
};

for (const entry of Object.values(table)) {
  Object.freeze(entry.keys);
  Object.freeze(entry.text);
  Object.freeze(entry);
}

// The record has no prototype, so a lookup by an inherited property name finds nothing.
export const textFunctions: Readonly<Record<string, TextFunction>> =
  Object.freeze(Object.assign(Object.create(null) as Record<string, TextFunction>, table));
