// No Proxy intrinsic. Use only captured intrinsics and own data descriptors.
// Never invoke a result's getters, iterator, coercions or toJSON method.
(() => {
  const { getPrototypeOf, getOwnPropertyDescriptor, hasOwn, setPrototypeOf } = Object;
  const { ownKeys } = Reflect;
  const { isArray } = Array;
  const { isInteger } = Number;
  const { stringify } = JSON;
  const object = Object.prototype;
  const array = Array.prototype;

  function record(value, size) {
    if (typeof value !== "object" || !value || isArray(value) ||
        (getPrototypeOf(value) !== object && getPrototypeOf(value) !== null) ||
        ownKeys(value).length !== size) throw null;
  }

  function field(value, key) {
    const descriptor = getOwnPropertyDescriptor(value, key);
    if (!descriptor || !descriptor.enumerable || !hasOwn(descriptor, "value")) throw null;
    return descriptor.value;
  }

  return value => {
    record(value, 1);
    const rows = field(value, "rows");
    if (!isArray(rows) || getPrototypeOf(rows) !== array || rows.length > 31 ||
        ownKeys(rows).length !== rows.length + 1) throw null;
    const clean = setPrototypeOf([], null);
    for (let i = 0; i < rows.length; i++) {
      const row = field(rows, i);
      record(row, 3);
      const day = field(row, "day");
      const unread = field(row, "unread");
      const meetings = field(row, "meetings");
      if (typeof day !== "string" || day.length !== 10 ||
          !isInteger(unread) || !isInteger(meetings)) throw null;
      clean[i] = { __proto__: null, day, unread, meetings };
    }
    return stringify({ __proto__: null, rows: clean });
  };
})()
