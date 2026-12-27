/** Thousands (DWT, tonnes) shown sensibly: 2 decimals under 10K, 1 under 100K, whole above ("3,210.113 mt" -> 3.21). */
export function fmtK(n: number): string {
  const f = n < 10 ? 100 : n < 100 ? 10 : 1;
  return String(Math.round(n * f) / f);
}
