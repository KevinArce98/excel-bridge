export const canonical = (value: unknown): unknown => {
  if (Array.isArray(value)) return Array.from(value, canonical);
  if (value instanceof Date) return `date:${value.toISOString()}`;
  if (value instanceof ArrayBuffer || ArrayBuffer.isView(value)) return value;
  if (value && typeof value === 'object') {
    return Object.fromEntries(
      Object.keys(value)
        .sort()
        .filter(
          key =>
            key !== '!margins' &&
            !(key === 'r' && typeof (value as Record<string, unknown>)[key] === 'string')
        )
        .map(key => [key, canonical((value as Record<string, unknown>)[key])])
    );
  }
  return value;
};

export const withTimeZone = (zone: string) => {
  const previous = process.env.TZ;
  return {
    set: () => {
      process.env.TZ = zone;
    },
    restore: () => {
      if (previous === undefined) delete process.env.TZ;
      else process.env.TZ = previous;
    },
  };
};
