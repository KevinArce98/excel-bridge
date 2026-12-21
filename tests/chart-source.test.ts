import { describe, expect, it } from 'vitest';
import { rewriteChartFormulas } from '../src/charts/source';
import { escapeRegExp } from '../src/core/regexp';

describe('rewriteChartFormulas', () => {
  it('rewrites formulas with and without attributes', () => {
    const xml = '<c:f>A1</c:f><c:f xml:space="preserve">B1&amp;C1</c:f><c:fmt>A1</c:fmt>';
    expect(rewriteChartFormulas(xml, formula => `${formula}<2`)).toBe(
      '<c:f>A1&lt;2</c:f><c:f xml:space="preserve">B1&amp;C1&lt;2</c:f><c:fmt>A1</c:fmt>'
    );
  });

  it('stays fast on many unclosed formula tags', () => {
    const xml = '<f '.repeat(60_000);
    const started = performance.now();
    expect(rewriteChartFormulas(xml, formula => formula)).toBe(xml);
    expect(performance.now() - started).toBeLessThan(200);
  });
});

describe('escapeRegExp', () => {
  it('escapes every special character', () => {
    const text = 'a.b\\c*d+e?f^g$h{i}j(k)l|m[n]';
    expect(new RegExp(`^${escapeRegExp(text)}$`).test(text)).toBe(true);
  });
});
