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
