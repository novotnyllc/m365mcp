// Worksheet functions that work on date and time serial numbers, and otherwise only on plain numbers.
// Each name maps to its complete argument list in request body order, with the exact spelling of
// the service metadata. The metadata leaves every argument and result untyped. The arguments named
// calcMethod and method are treated as true or false values and every other argument and every
// result as a finite number. That typing follows the argument names and is a local restriction.
// A serial number counts days in the date system of the hosting workbook, which starts in 1900 or
// in 1904, so the same number can mean two different days. Functions that read the clock, parse
// date text or take a list of holidays stay out.
const table: Record<string, readonly string[]> = {
  accrInt: ["issue", "firstInterest", "settlement", "rate", "par", "frequency", "basis", "calcMethod"],
  accrIntM: ["issue", "settlement", "rate", "par", "basis"],
  amorDegrc: ["cost", "datePurchased", "firstPeriod", "salvage", "period", "rate", "basis"],
  amorLinc: ["cost", "datePurchased", "firstPeriod", "salvage", "period", "rate", "basis"],
  coupDayBs: ["settlement", "maturity", "frequency", "basis"],
  coupDays: ["settlement", "maturity", "frequency", "basis"],
  coupDaysNc: ["settlement", "maturity", "frequency", "basis"],
  coupNcd: ["settlement", "maturity", "frequency", "basis"],
  coupNum: ["settlement", "maturity", "frequency", "basis"],
  coupPcd: ["settlement", "maturity", "frequency", "basis"],
  date: ["year", "month", "day"],
  day: ["serialNumber"],
  days: ["endDate", "startDate"],
  days360: ["startDate", "endDate", "method"],
  disc: ["settlement", "maturity", "pr", "redemption", "basis"],
  duration: ["settlement", "maturity", "coupon", "yld", "frequency", "basis"],
  edate: ["startDate", "months"],
  eoMonth: ["startDate", "months"],
  hour: ["serialNumber"],
  intRate: ["settlement", "maturity", "investment", "redemption", "basis"],
  isoWeekNum: ["date"],
  mduration: ["settlement", "maturity", "coupon", "yld", "frequency", "basis"],
  minute: ["serialNumber"],
  month: ["serialNumber"],
  oddFPrice: ["settlement", "maturity", "issue", "firstCoupon", "rate", "yld", "redemption", "frequency", "basis"],
  oddFYield: ["settlement", "maturity", "issue", "firstCoupon", "rate", "pr", "redemption", "frequency", "basis"],
  oddLPrice: ["settlement", "maturity", "lastInterest", "rate", "yld", "redemption", "frequency", "basis"],
  oddLYield: ["settlement", "maturity", "lastInterest", "rate", "pr", "redemption", "frequency", "basis"],
  price: ["settlement", "maturity", "rate", "yld", "redemption", "frequency", "basis"],
  priceDisc: ["settlement", "maturity", "discount", "redemption", "basis"],
  priceMat: ["settlement", "maturity", "issue", "rate", "yld", "basis"],
  received: ["settlement", "maturity", "investment", "discount", "basis"],
  second: ["serialNumber"],
  tbillEq: ["settlement", "maturity", "discount"],
  tbillPrice: ["settlement", "maturity", "discount"],
  tbillYield: ["settlement", "maturity", "pr"],
  time: ["hour", "minute", "second"],
  weekday: ["serialNumber", "returnType"],
  weekNum: ["serialNumber", "returnType"],
  year: ["serialNumber"],
  yearFrac: ["startDate", "endDate", "basis"],
  yield: ["settlement", "maturity", "rate", "pr", "redemption", "frequency", "basis"],
  yieldDisc: ["settlement", "maturity", "pr", "redemption", "basis"],
  yieldMat: ["settlement", "maturity", "issue", "rate", "pr", "basis"],
};

for (const names of Object.values(table)) Object.freeze(names);

// The record has no prototype, so a lookup by an inherited property name finds nothing.
export const dateFunctions: Readonly<Record<string, readonly string[]>> =
  Object.freeze(Object.assign(Object.create(null) as Record<string, readonly string[]>, table));
