const POINTS_PER_UNIT: Record<string, number> = {
  pt: 1,
  in: 72,
  cm: 28.346456692913385,
  mm: 2.834645669291339,
  pc: 12,
  px: 0.75,
};

const LENGTH = /^\s*(\d*\.?\d+(?:[eE][-+]?\d+)?)\s*(pt|in|cm|mm|pc|px)\s*$/;

export const POINTS_PER_WIDTH_UNIT = 5.25;

export const lengthInPoints = (text: string | undefined): number | undefined => {
  const match = text === undefined ? null : LENGTH.exec(text);
  return match ? Number(match[1]) * POINTS_PER_UNIT[match[2]] : undefined;
};

export const roundTo = (value: number, digits: number): number => {
  const scale = 10 ** digits;
  return Math.round(value * scale) / scale;
};
