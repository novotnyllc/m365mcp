// Worksheet functions with a true or false argument or result, and otherwise only plain numbers.
// Each name maps to its complete argument list in request body order, with the exact spelling of
// the service metadata. The metadata leaves every argument and result untyped. The arguments
// named cumulative, noSwitch and logical are treated as true or false values, as are the results
// of isEven, isOdd and not. That typing follows the argument names and is a local restriction.
// Functions that take date serials or return text stay out.
const table: Record<string, readonly string[]> = {
  beta_Dist: ["x", "alpha", "beta", "cumulative", "A", "B"],
  binom_Dist: ["numberS", "trials", "probabilityS", "cumulative"],
  chiSq_Dist: ["x", "degFreedom", "cumulative"],
  expon_Dist: ["x", "lambda", "cumulative"],
  f_Dist: ["x", "degFreedom1", "degFreedom2", "cumulative"],
  gamma_Dist: ["x", "alpha", "beta", "cumulative"],
  hypGeom_Dist: ["sampleS", "numberSample", "populationS", "numberPop", "cumulative"],
  isEven: ["number"],
  isOdd: ["number"],
  logNorm_Dist: ["x", "mean", "standardDev", "cumulative"],
  negBinom_Dist: ["numberF", "numberS", "probabilityS", "cumulative"],
  norm_Dist: ["x", "mean", "standardDev", "cumulative"],
  norm_S_Dist: ["z", "cumulative"],
  not: ["logical"],
  poisson_Dist: ["x", "mean", "cumulative"],
  t_Dist: ["x", "degFreedom", "cumulative"],
  vdb: ["cost", "salvage", "life", "startPeriod", "endPeriod", "factor", "noSwitch"],
  weibull_Dist: ["x", "alpha", "beta", "cumulative"],
};

for (const names of Object.values(table)) Object.freeze(names);

// The record has no prototype, so a lookup by an inherited property name finds nothing.
export const booleanFunctions: Readonly<Record<string, readonly string[]>> =
  Object.freeze(Object.assign(Object.create(null) as Record<string, readonly string[]>, table));
