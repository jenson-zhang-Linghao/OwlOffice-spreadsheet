import { describe, expect, it } from "vitest";
import { fitPolynomial, fitTrend } from "../../src/model/ChartTrend";

describe("linear chart regression", () => {
  it("keeps category positions across gaps", () => {
    const fit = fitTrend([3, null, 7, 9])!;
    expect(fit.slope).toBeCloseTo(2);
    expect(fit.intercept).toBeCloseTo(1);
    expect(fit.rSquared).toBeCloseTo(1);
  });

  it("uses unsorted X coordinates and skips incomplete pairs", () => {
    const fit = fitTrend([21, 5, 100, 9, null], [10, 2, null, 4, 90])!;
    expect(fit.startValue).toBeCloseTo(5);
    expect(fit.endValue).toBeCloseTo(21);
    expect(fit.slope).toBeCloseTo(2);
    expect(fit.intercept).toBeCloseTo(1);
  });

  it("recalculates when data changes and avoids degenerate regressions", () => {
    const values = [1, 3, 5];
    expect(fitTrend(values)?.rSquared).toBeCloseTo(1);
    values[2] = 1;
    expect(fitTrend(values)?.rSquared).toBeCloseTo(0);
    expect(fitTrend([2, 2, 2])?.rSquared).toBeUndefined();
    expect(fitTrend([2, 3], [7, 7])).toBeUndefined();
    expect(fitTrend([null, 3])).toBeUndefined();
    expect(fitTrend([1e200, 2e200, 3e200])?.rSquared).toBeCloseTo(1);
  });
});

describe("polynomial chart regression", () => {
  it.each([2, 3, 4, 5, 6])("recovers degree %i curves across category gaps", order => {
    const f = (x: number) => x ** order - 3 * x + 2;
    const fit = fitPolynomial([1, 2, 3, 4, 5, 6, 7, 8, 9].map(x => x === 4 ? null : f(x)), undefined, order)!;
    expect(fit.rSquared).toBeCloseTo(1, 12);
    expect(fit.samples[0]).toBeCloseTo(f(1), 6);
    expect(fit.samples[100]).toBeCloseTo(f(5), 6);
    expect(fit.samples[200]).toBeCloseTo(f(9), 6);
    if (order === 2) expect(fit.equation).toBe("y = x² − 3x + 2");
  });

  it("uses actual XY values with large offsets, duplicates, gaps and unsorted pairs", () => {
    const fit = fitPolynomial([9, 1, null, 0, 4, 1, 42], [45003, 45001, 46000, 45000, 45002, 45001, null], 2)!;
    expect(fit.samples[0]).toBeCloseTo(0);
    expect(fit.samples[100]).toBeCloseTo(2.25);
    expect(fit.samples[200]).toBeCloseTo(9);
    expect(fit.rSquared).toBeCloseTo(1);
    expect(fit.equation).not.toMatch(/NaN|Infinity/);
  });

  it("computes residuals for noisy data, including repeated observations", () => {
    const fit = fitPolynomial([1, -1, 3, 1], [-1, 0, 0, 1], 2)!;
    expect(fit.rSquared).toBeCloseTo(0);
    expect(fit.samples[100]).toBeCloseTo(1);
    expect(fitPolynomial([4, 4, 4], undefined, 2)?.rSquared).toBeUndefined();
  });

  it("rejects unsupported orders and insufficient distinct X coordinates", () => {
    for (const order of [1, 2.5, 7]) expect(fitPolynomial([1, 2, 3, 4], undefined, order)).toBeUndefined();
    expect(fitPolynomial([1, 2, 3, null], [1, 2, 2, 3], 2)).toBeUndefined();
    expect(fitPolynomial([1, 2, 3, 4, 5, 6], undefined, 6)).toBeUndefined();
  });
});
