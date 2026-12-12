/**
 * Draws a ChartSpec as SVG the way Excel's default chart styles look (Office theme colors,
 * gray axis text, light gridlines, legend at the bottom). Preview only: in Excel the chart is a
 * real chart object.
 */
import { theme } from "../render/theme";
import type { ChartSpec } from "../sheet/types";

const AXIS = "#595959";
const GRID = "#D9D9D9";
const FONT = `font-family="Calibri, Carlito, 'Liberation Sans', sans-serif"`;

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const color = (i: number) => theme.series[i % theme.series.length];

function niceMax(max: number): number {
  if (max <= 0) return 1;
  const exp = 10 ** Math.floor(Math.log10(max));
  for (const m of [1, 2, 2.5, 5, 10]) if (m * exp >= max) return m * exp;
  return 10 * exp;
}

const fmt = (n: number) =>
  Math.abs(n) >= 1e6 ? `${+(n / 1e6).toFixed(1)}M` : Math.abs(n) >= 1e4 ? `${+(n / 1e3).toFixed(0)}K` : String(+n.toFixed(2));

export function chartSvg(spec: ChartSpec, width: number, height: number): string {
  const { series, categories } = spec.cache;
  const legendH = spec.legend ? 22 : 0;
  const parts: string[] = [];
  const pie = spec.kind === "Pie" || spec.kind === "Doughnut";
  if (pie) parts.push(pieChart(spec, width, height - legendH));
  else if (spec.kind === "Radar") parts.push(radarChart(spec, width, height - legendH));
  else parts.push(axisChart(spec, width, height - legendH));
  if (spec.legend) {
    const names = pie ? categories : series.map((s) => s.name);
    const total = names.reduce((w, n) => w + n.length * 6 + 26, 0);
    let x = Math.max(6, (width - total) / 2);
    names.forEach((n, i) => {
      parts.push(`<rect x="${x}" y="${height - 15}" width="8" height="8" fill="${color(i)}"/>`);
      parts.push(`<text x="${x + 12}" y="${height - 8}" font-size="10" fill="${AXIS}" ${FONT}>${esc(n)}</text>`);
      x += n.length * 6 + 26;
    });
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">${parts.join("")}</svg>`;
}

function axisChart(spec: ChartSpec, width: number, height: number): string {
  const { series } = spec.cache;
  const scatter = spec.kind === "XYScatter";
  const horizontal = spec.kind.startsWith("Bar");
  const stacked = spec.kind.endsWith("Stacked") || spec.kind === "BarStacked100";
  const percent = spec.kind === "BarStacked100";
  const categories = scatter ? [] : spec.cache.categories;
  const n = scatter ? 0 : Math.max(categories.length, ...series.map((s) => s.values.length));
  const out: string[] = [];

  const left = 46;
  const right = 12;
  const top = 12;
  const bottom = 26 + (spec.xTitle ? 14 : 0);
  const plotW = Math.max(10, width - left - right - (spec.yTitle ? 14 : 0));
  const plotH = Math.max(10, height - top - bottom);
  const x0 = left + (spec.yTitle ? 14 : 0);

  const totals = Array.from({ length: n }, (_, i) => series.reduce((t, s) => t + Math.max(0, s.values[i] ?? 0), 0));
  const vmax = percent
    ? 1
    : niceMax(
        stacked ? Math.max(0, ...totals) : Math.max(0, ...series.flatMap((s) => s.values.map((v) => v ?? 0))),
      );
  const xmax = scatter ? niceMax(Math.max(0, ...series.flatMap((s) => s.x ?? []))) : 0;

  // Value gridlines and labels.
  for (let k = 0; k <= 4; k++) {
    const v = (vmax * k) / 4;
    const label = percent ? `${k * 25}%` : fmt(v);
    if (horizontal) {
      const x = x0 + (plotW * k) / 4;
      out.push(`<line x1="${x}" y1="${top}" x2="${x}" y2="${top + plotH}" stroke="${GRID}"/>`);
      out.push(`<text x="${x}" y="${top + plotH + 14}" font-size="9" fill="${AXIS}" text-anchor="middle" ${FONT}>${label}</text>`);
    } else {
      const y = top + plotH - (plotH * k) / 4;
      out.push(`<line x1="${x0}" y1="${y}" x2="${x0 + plotW}" y2="${y}" stroke="${GRID}"/>`);
      out.push(`<text x="${x0 - 5}" y="${y + 3}" font-size="9" fill="${AXIS}" text-anchor="end" ${FONT}>${label}</text>`);
    }
  }
  if (scatter) {
    for (let k = 0; k <= 4; k++) {
      const x = x0 + (plotW * k) / 4;
      out.push(`<text x="${x}" y="${top + plotH + 14}" font-size="9" fill="${AXIS}" text-anchor="middle" ${FONT}>${fmt((xmax * k) / 4)}</text>`);
    }
    series.forEach((s, si) =>
      s.values.forEach((v, i) => {
        const cx = x0 + ((s.x?.[i] ?? 0) / xmax) * plotW;
        const cy = top + plotH - ((v ?? 0) / vmax) * plotH;
        out.push(`<circle cx="${cx}" cy="${cy}" r="3.5" fill="${color(si)}"/>`);
      }),
    );
  } else if (n > 0) {
    const band = (horizontal ? plotH : plotW) / n;
    categories.slice(0, n).forEach((c, i) => {
      if (horizontal) {
        const y = top + band * i + band / 2;
        out.push(`<text x="${x0 - 5}" y="${y + 3}" font-size="9" fill="${AXIS}" text-anchor="end" ${FONT}>${esc(c)}</text>`);
      } else {
        const x = x0 + band * i + band / 2;
        out.push(`<text x="${x}" y="${top + plotH + 14}" font-size="9" fill="${AXIS}" text-anchor="middle" ${FONT}>${esc(c)}</text>`);
      }
    });
    if (spec.kind === "Line" || spec.kind === "LineMarkers" || spec.kind === "Area" || spec.kind === "AreaStacked") {
      const area = spec.kind.startsWith("Area");
      series.forEach((s, si) => {
        const pts = s.values.map((v, i) => [x0 + band * i + band / 2, top + plotH - ((v ?? 0) / vmax) * plotH]);
        if (!pts.length) return;
        const path = spec.smooth ? smoothPath(pts) : `M${pts.map((p) => p.join(",")).join("L")}`;
        if (area) {
          out.push(`<path d="${path}L${pts.at(-1)![0]},${top + plotH}L${pts[0][0]},${top + plotH}Z" fill="${color(si)}" fill-opacity="0.85"/>`);
        } else {
          out.push(`<path d="${path}" fill="none" stroke="${color(si)}" stroke-width="2.25" stroke-linejoin="round"/>`);
        }
      });
    } else {
      // Columns or bars, clustered or stacked.
      const groups = stacked ? 1 : Math.max(1, series.length);
      const inner = band * 0.62;
      const barW = inner / groups;
      for (let i = 0; i < n; i++) {
        let acc = 0;
        series.forEach((s, si) => {
          const raw = Math.max(0, s.values[i] ?? 0);
          const v = percent ? (totals[i] ? raw / totals[i] : 0) : raw;
          const len = (v / vmax) * (horizontal ? plotW : plotH);
          const off = (stacked ? 0 : si * barW) + (band - inner) / 2 + band * i;
          const start = (acc / vmax) * (horizontal ? plotW : plotH);
          if (horizontal) {
            out.push(`<rect x="${x0 + start}" y="${top + off}" width="${len}" height="${barW}" fill="${color(si)}"/>`);
          } else {
            out.push(`<rect x="${x0 + off}" y="${top + plotH - start - len}" width="${barW}" height="${len}" fill="${color(si)}"/>`);
          }
          if (stacked) acc += v;
        });
      }
    }
  }
  out.push(`<line x1="${x0}" y1="${top + plotH}" x2="${x0 + plotW}" y2="${top + plotH}" stroke="${GRID}"/>`);
  if (spec.xTitle) {
    out.push(`<text x="${x0 + plotW / 2}" y="${height - 4}" font-size="10" fill="${AXIS}" text-anchor="middle" ${FONT}>${esc(spec.xTitle)}</text>`);
  }
  if (spec.yTitle) {
    const cy = top + plotH / 2;
    out.push(`<text x="10" y="${cy}" font-size="10" fill="${AXIS}" text-anchor="middle" transform="rotate(-90 10 ${cy})" ${FONT}>${esc(spec.yTitle)}</text>`);
  }
  return out.join("");
}

function smoothPath(pts: number[][]): string {
  let d = `M${pts[0].join(",")}`;
  for (let i = 1; i < pts.length; i++) {
    const [x1, y1] = pts[i - 1];
    const [x2, y2] = pts[i];
    const mx = (x1 + x2) / 2;
    d += `C${mx},${y1} ${mx},${y2} ${x2},${y2}`;
  }
  return d;
}

function pieChart(spec: ChartSpec, width: number, height: number): string {
  const values = (spec.cache.series[0]?.values ?? []).map((v) => Math.max(0, v ?? 0));
  const total = values.reduce((a, b) => a + b, 0);
  if (!total) return "";
  const r = Math.max(10, Math.min(width, height) / 2 - 14);
  const cx = width / 2;
  const cy = height / 2 + 2;
  const hole = spec.kind === "Doughnut" ? r * 0.5 : 0;
  let angle = -Math.PI / 2;
  const out: string[] = [];
  values.forEach((v, i) => {
    const a2 = angle + (v / total) * Math.PI * 2;
    const large = a2 - angle > Math.PI ? 1 : 0;
    const p = (a: number, rad: number) => `${cx + rad * Math.cos(a)},${cy + rad * Math.sin(a)}`;
    const d = hole
      ? `M${p(angle, r)}A${r},${r} 0 ${large} 1 ${p(a2, r)}L${p(a2, hole)}A${hole},${hole} 0 ${large} 0 ${p(angle, hole)}Z`
      : `M${cx},${cy}L${p(angle, r)}A${r},${r} 0 ${large} 1 ${p(a2, r)}Z`;
    out.push(`<path d="${d}" fill="${color(i)}" stroke="#FFFFFF" stroke-width="1.5"/>`);
    angle = a2;
  });
  return out.join("");
}

function radarChart(spec: ChartSpec, width: number, height: number): string {
  const cats = spec.cache.categories;
  const n = cats.length;
  if (n < 3) return "";
  const vmax = niceMax(Math.max(0, ...spec.cache.series.flatMap((s) => s.values.map((v) => v ?? 0))));
  const r = Math.min(width, height) / 2 - 22;
  const cx = width / 2;
  const cy = height / 2;
  const at = (i: number, f: number) => {
    const a = -Math.PI / 2 + (i / n) * Math.PI * 2;
    return [cx + r * f * Math.cos(a), cy + r * f * Math.sin(a)];
  };
  const out: string[] = [];
  for (let k = 1; k <= 4; k++) {
    out.push(`<polygon points="${cats.map((_, i) => at(i, k / 4).join(",")).join(" ")}" fill="none" stroke="${GRID}"/>`);
  }
  cats.forEach((c, i) => {
    const [x, y] = at(i, 1.12);
    out.push(`<text x="${x}" y="${y + 3}" font-size="9" fill="${AXIS}" text-anchor="middle" ${FONT}>${esc(c)}</text>`);
  });
  spec.cache.series.forEach((s, si) => {
    const pts = cats.map((_, i) => at(i, (s.values[i] ?? 0) / vmax).join(",")).join(" ");
    out.push(`<polygon points="${pts}" fill="none" stroke="${color(si)}" stroke-width="2"/>`);
  });
  return out.join("");
}
