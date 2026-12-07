// Deep freezing for the read models the facade hands out, so a consumer cannot mutate them.

/** Recursively freeze plain objects and arrays (idempotent). */
export function deepFreezeValue<T>(value: T): T {
  if (value === null || typeof value !== 'object') return value;
  if (Object.isFrozen(value)) return value;
  if (Array.isArray(value)) {
    for (const item of value) deepFreezeValue(item);
    return Object.freeze(value);
  }
  const record = value as Record<string, unknown>;
  for (const key of Object.keys(record)) deepFreezeValue(record[key]);
  return Object.freeze(value);
}
