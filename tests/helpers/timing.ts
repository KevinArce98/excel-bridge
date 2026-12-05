export const fastestRunMs = (run: () => void, attempts = 3): number => {
  let fastest = Infinity;
  for (let attempt = 0; attempt < attempts; attempt++) {
    const started = performance.now();
    run();
    fastest = Math.min(fastest, performance.now() - started);
  }
  return fastest;
};

export const timingNoiseMs = 50;

export const allowedGrowthMs = (baselineMs: number, growthFactor: number): number =>
  baselineMs * growthFactor + timingNoiseMs;

export const fastestPairMs = (
  small: () => void,
  large: () => void,
  attempts = 5
): { smallMs: number; largeMs: number } => {
  let smallMs = Infinity;
  let largeMs = Infinity;
  for (let attempt = 0; attempt < attempts; attempt++) {
    smallMs = Math.min(smallMs, fastestRunMs(small, 1));
    largeMs = Math.min(largeMs, fastestRunMs(large, 1));
  }
  return { smallMs, largeMs };
};
