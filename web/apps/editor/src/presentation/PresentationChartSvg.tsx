import type { PresentationV5ChartSpec } from "@open-office/schema";
import { chartDisplay } from "./chartDisplay.js";

export function PresentationChartSvg({ spec }: { spec: PresentationV5ChartSpec }) {
  const { color, legend, position, fraction } = chartDisplay(spec);
  const W = 480;
  const H = 300;
  const padL = 48;
  const padR = 20;
  const padT = spec.title ? 40 : 20;
  const padB = 56;
  const pw = W - padL - padR;
  const ph = H - padT - padB;
  const count = Math.max(1, spec.categories.length);
  const yFor = (v: number) => padT + ph * (1 - position(v));
  const xFor = (v: number) => padL + pw * position(v);
  const horizontal = spec.chartType === "bar";

  return (
    <svg data-chart={spec.chartType} viewBox={`0 0 ${W} ${H}`} style={{ width: "100%", height: "100%", background: "#ffffff", borderRadius: 6 }} role="img" aria-label={spec.title ?? "图表"}>
      {spec.title && (
        <text x={W / 2} y="24" textAnchor="middle" fontSize="15" fontWeight="650" fill="#192033">
          {spec.title}
        </text>
      )}
      {spec.chartType === "pie" && spec.series[0] ? (
        (() => {
          let angle = -Math.PI / 2;
          const cx = W / 2;
          const cy = padT + ph / 2;
          const r = Math.min(pw, ph) * 0.4;
          return spec.series[0].values.map((v, i) => {
            const sweep = fraction(v) * Math.PI * 2;
            if (!sweep) return null;
            if (sweep >= 2 * Math.PI) return <circle key={i} cx={cx} cy={cy} r={r} fill={color(i)} />;
            const x1 = cx + r * Math.cos(angle);
            const y1 = cy + r * Math.sin(angle);
            const end = angle + sweep;
            const x2 = cx + r * Math.cos(end);
            const y2 = cy + r * Math.sin(end);
            const large = sweep > Math.PI ? 1 : 0;
            angle = end;
            return (
              <path
                key={i}
                d={`M${cx},${cy} L${x1},${y1} A${r},${r} 0 ${large} 1 ${x2},${y2} Z`}
                fill={color(i)}
                stroke="#ffffff"
                strokeWidth="1.5"
              />
            );
          });
        })()
      ) : (
        <>
          <line x1={padL} x2={W - padR} y1={yFor(0)} y2={yFor(0)} stroke="#cbd5e1" strokeWidth="1.2" />
          <line x1={xFor(0)} x2={xFor(0)} y1={padT} y2={padT + ph} stroke="#cbd5e1" strokeWidth="1.2" />
          {spec.chartType === "line" ? (
            spec.series.map((s, si) => {
              const col = color(si);
              const d = s.values
                .map((v, i) => `${i === 0 ? "M" : "L"}${padL + ((i + 0.5) * pw) / count},${yFor(v)}`)
                .join(" ");
              return <g key={si}>
                <path d={d} fill="none" stroke={col} strokeWidth="2.8" strokeLinecap="round" />
                {s.values.map((v, i) => <circle key={i} cx={padL + (i + .5) * pw / count} cy={yFor(v)} r={3} fill={col} />)}
              </g>;
            })
          ) : (
            spec.series.map((s, si) => {
              const col = color(si);
              const band = (horizontal ? ph : pw) / count;
              const slot = band * .72 / Math.max(1, spec.series.length);
              return s.values.map((v, i) => {
                const offset = (i + .14) * band + si * slot;
                return horizontal
                  ? <rect key={i} x={Math.min(xFor(v), xFor(0))} y={padT + offset} width={Math.abs(xFor(v) - xFor(0))} height={slot * .9} rx="2" fill={col} />
                  : <rect key={i} x={padL + offset} y={Math.min(yFor(v), yFor(0))} width={slot * .9} height={Math.abs(yFor(v) - yFor(0))} rx="2" fill={col} />;
              });
            })
          )}
          {spec.categories.map((cat, idx) => (
            <text key={idx} x={horizontal ? padL - 5 : padL + ((idx + 0.5) * pw) / count}
              y={horizontal ? padT + (idx + .5) * ph / count + 4 : padT + ph + 18} textAnchor={horizontal ? "end" : "middle"} fontSize="11" fill="#475569">
              {cat}
            </text>
          ))}
        </>
      )}
      <g data-legend="">
        {legend.map(({ color, label, text }, i) => {
          const slot = Math.min(152, (W - 12) / legend.length);
          const x = W / 2 + (i - legend.length / 2) * slot;
          return <g key={i} transform={`translate(${x}, 282)`}>
            <title>{label}</title>
            <line x1={6} x2={15} stroke={color} strokeWidth={7} strokeLinecap="round" />
            <text x={24} y={4} fontSize={12} fill="#475569">{text}</text>
          </g>;
        })}
      </g>
    </svg>
  );
}
