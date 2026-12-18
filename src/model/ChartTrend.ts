import { isPolynomialOrder, supportsChartAnalysis, trendOrder, type ChartData, type SheetChart } from "./SheetChart";

export interface LinearFit {
  slope: number;
  intercept: number;
  rSquared?: number;
  startValue: number;
  endValue: number;
}

// Category charts use 1-based positions (including gaps). XY plots use
// numeric x values and exclude incomplete pairs, just like the points drawn.
export function fitTrend(values: (number | null)[], xs?: (number | null)[]): LinearFit | undefined {
  let first = -1, last = -1, count = 0, maxX = 0, maxY = 0;
  const xAt = (i: number) => xs ? xs[i] : i + 1;
  for (let i = 0; i < values.length; i++) {
    const x = xAt(i), y = values[i];
    if (x == null || y == null) continue;
    if (first < 0 || x < xAt(first)!) first = i;
    if (last < 0 || x > xAt(last)!) last = i;
    maxX = Math.max(maxX, Math.abs(x));
    maxY = Math.max(maxY, Math.abs(y));
    count++;
  }
  if (count < 2 || first === last) return;
  if (!maxY) maxY = 1;
  // Scale before computing centered sums to avoid overflow for large cells.
  let meanX = 0, meanY = 0, n = 0, xx = 0, xy = 0, yy = 0;
  for (let i = 0; i < values.length; i++) {
    const rawX = xAt(i), rawY = values[i];
    if (rawX == null || rawY == null) continue;
    const x = rawX / maxX, y = rawY / maxY;
    const dx = x - meanX, dy = y - meanY;
    n++;
    meanX += dx / n;
    meanY += dy / n;
    xx += dx * (x - meanX);
    xy += dx * (y - meanY);
    yy += dy * (y - meanY);
  }
  if (!(xx > 0)) return;
  const gradient = xy / xx;
  const offset = meanY - gradient * meanX;
  const estimate = (i: number) => (meanY + gradient * (xAt(i)! / maxX - meanX)) * maxY;
  const slope = gradient * (maxY / maxX);
  const intercept = Math.abs(offset) < Number.EPSILON * 8 ? 0 : offset * maxY;
  const startValue = estimate(first), endValue = estimate(last);
  if (![slope, intercept, startValue, endValue].every(Number.isFinite)) return;
  const rSquared = yy > 0 ? Math.min(1, (xy / Math.sqrt(xx) / Math.sqrt(yy)) ** 2) : undefined;
  return { slope, intercept, rSquared, startValue, endValue };
}

export interface TrendCurve {
  // Uniform samples over the observed X interval, including both endpoints.
  samples: number[];
  rSquared?: number;
  equation: string;
}

function equation(coefficients: number[], variable = "x") {
  const terms: string[] = [];
  for (let i = coefficients.length - 1; i >= 0; i--) {
    const value = coefficients[i];
    if (!value) continue;
    const sign = value < 0 ? (terms.length ? " − " : "−") : terms.length ? " + " : "";
    const magnitude = Number(Math.abs(value).toPrecision(5));
    const power = i ? variable + (i === 1 ? "" : "²³⁴⁵⁶"[i - 2]) : "";
    terms.push(sign + (magnitude === 1 && i ? "" : magnitude) + power);
  }
  return "y = " + (terms.join("") || "0");
}

// Convert from t = (x - center) / radius to powers of x for the label only.
// Evaluate the curve in t to avoid cancellation for dates and large X offsets.
function polynomialEquation(coefficients: number[], center: number, radius: number) {
  let terms = [coefficients.at(-1)!];
  let bounds = [Math.abs(terms[0])];
  for (let i = coefficients.length - 2; i >= 0; i--) {
    const next = [coefficients[i], ...terms.map(value => value / radius)];
    const absolute = [Math.abs(coefficients[i]), ...bounds.map(value => value / radius)];
    terms.forEach((value, j) => {
      next[j] -= value * (center / radius);
      absolute[j] += bounds[j] * Math.abs(center / radius);
    });
    bounds = absolute;
    terms = next;
  }
  if (terms.every(Number.isFinite) && bounds.every(Number.isFinite) && Math.abs(center / radius) < 100) {
    // Avoid displaying round-off terms from cancellation during expansion.
    return equation(terms.map((value, i) => Math.abs(value) < bounds[i] * 1e-13 ? 0 : value));
  }
  const offset = center ? ` ${center > 0 ? "−" : "+"} ${Math.abs(center)}` : "";
  return equation(coefficients, `((x${offset})/${radius})`);
}

export function fitPolynomial(values: (number | null)[], xs: (number | null)[] | undefined, order: number): TrendCurve | undefined {
  if (!isPolynomialOrder(order)) return;
  const xAt = (i: number) => xs ? xs[i] : i + 1;
  let min = Infinity, max = -Infinity, scale = 0;
  const distinct = new Set<number>();
  for (let i = 0; i < values.length; i++) {
    const x = xAt(i), y = values[i];
    if (x == null || y == null) continue;
    if (distinct.size <= order) distinct.add(x);
    min = Math.min(min, x);
    max = Math.max(max, x);
    scale = Math.max(scale, Math.abs(y));
  }
  if (distinct.size <= order) return;
  const center = min / 2 + max / 2, radius = max / 2 - min / 2;
  if (!(radius > 0)) return;
  scale ||= 1;

  // Streaming QR via Givens rotations. Only the triangular factor and one
  // incoming row are stored, even for an entire column of observations.
  const size = order + 1;
  const r = Array.from({ length: size }, () => new Float64Array(size + 1));
  const row = new Float64Array(size + 1);
  let n = 0, mean = 0, total = 0, residual = 0;
  for (let i = 0; i < values.length; i++) {
    const x = xAt(i), y = values[i];
    if (x == null || y == null) continue;
    const t = (x - center) / radius;
    row[0] = 1;
    for (let j = 1; j < size; j++) row[j] = t * row[j - 1];
    row[size] = y / scale;
    const delta = row[size] - mean;
    mean += delta / ++n;
    total += delta * (row[size] - mean);
    for (let j = 0; j < size; j++) {
      if (!row[j]) continue;
      const norm = Math.hypot(r[j][j], row[j]);
      const c = r[j][j] / norm, s = row[j] / norm;
      r[j][j] = norm;
      for (let k = j + 1; k <= size; k++) {
        const previous = r[j][k];
        r[j][k] = c * previous + s * row[k];
        row[k] = c * row[k] - s * previous;
      }
    }
    residual += row[size] ** 2;
  }
  const coefficients = new Array<number>(size);
  for (let j = order; j >= 0; j--) {
    if (!(r[j][j] > Number.EPSILON * size * r[0][0])) return;
    let value = r[j][size];
    for (let k = j + 1; k < size; k++) value -= r[j][k] * coefficients[k];
    coefficients[j] = value / r[j][j];
  }
  const samples = Array.from({ length: 201 }, (_, i) => {
    const t = i / 100 - 1;
    return coefficients.reduceRight((sum, value) => sum * t + value, 0) * scale;
  });
  if (!samples.every(Number.isFinite)) return;
  const display = coefficients.map(value => Math.abs(value) < 1e-13 ? 0 : value * scale);
  if (!display.every(Number.isFinite)) return;
  return {
    samples, equation: polynomialEquation(display, center, radius),
    rSquared: total > 0 ? Math.max(0, 1 - residual / total) : undefined,
  };
}

export function chartTrends(chart: Pick<SheetChart, "kind" | "grouping" | "format">, data: ChartData): Array<TrendCurve | undefined> {
  if (!supportsChartAnalysis(chart.kind, chart.grouping)) return [];
  return data.series.map((entry, index) => {
    const order = trendOrder(chart.format?.series?.[index]);
    if (!order) return;
    const numbers = entry.categoryNumbers ?? data.categoryNumbers;
    const xs = chart.kind === "scatter" && numbers.some(x => x !== null) ? numbers : undefined;
    if (order > 1) return fitPolynomial(entry.values, xs, order);
    const fit = fitTrend(entry.values, xs);
    if (fit) return {
      samples: [fit.startValue, fit.endValue],
      equation: equation([fit.intercept, fit.slope]),
      rSquared: fit.rSquared,
    };
  });
}
