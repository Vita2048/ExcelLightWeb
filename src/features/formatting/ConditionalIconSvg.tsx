import { iconSetCount, type IconSetName } from '../../core/conditional-format';

function iconColor(iconSet: IconSetName, index: number, count: number): string {
  if (iconSet.includes('Gray')) return index === count - 1 ? '#d0d7de' : index === 0 ? '#6e7681' : '#9aa2ad';
  if (iconSet === '4RedToBlack') return ['#6e7681', '#9aa2ad', '#e88b8b', '#e05252'][index]!;
  if (count === 3) return ['#e05252', '#f0b429', '#4caf50'][index]!;
  if (count === 4) return ['#e05252', '#e67e22', '#f0b429', '#4caf50'][index]!;
  return ['#e05252', '#e67e22', '#f0b429', '#8cc665', '#4caf50'][index]!;
}

export function ConditionalIconShape({
  iconSet,
  index,
  cx = 8,
  cy = 8,
}: {
  readonly iconSet: IconSetName;
  readonly index: number;
  readonly cx?: number;
  readonly cy?: number;
}) {
  const count = iconSetCount(iconSet);
  const c = iconColor(iconSet, index, count);

  if (iconSet.includes('Arrows')) {
    const deg = count === 3
      ? [180, 90, 0][index]!
      : count === 4
        ? [180, 135, 45, 0][index]!
        : [180, 135, 90, 45, 0][index]!;
    return (
      <g transform={`translate(${cx} ${cy}) rotate(${deg})`}>
        <path d="M0 -5 L4 0 H1.6 V5 H-1.6 V0 H-4 Z" fill={c} />
      </g>
    );
  }
  if (iconSet === '3Triangles') {
    if (index === 2) return <path d={`M${cx} ${cy - 5} L${cx + 5} ${cy + 4} H${cx - 5} Z`} fill={c} />;
    if (index === 1) return <rect x={cx - 4.5} y={cy - 1.5} width="9" height="3" fill={c} />;
    return <path d={`M${cx - 5} ${cy - 4} H${cx + 5} L${cx} ${cy + 5} Z`} fill={c} />;
  }
  if (iconSet === '3Flags') {
    return (
      <g>
        <path d={`M${cx - 3} ${cy - 5} V${cy + 5}`} stroke="#c8ced6" strokeWidth="1.2" />
        <path d={`M${cx - 2.5} ${cy - 5} L${cx + 4.5} ${cy - 2.2} L${cx - 2.5} ${cy + 0.6} Z`} fill={c} />
      </g>
    );
  }
  if (iconSet === '3Signs') {
    if (index === 2) return <circle cx={cx} cy={cy} r="5" fill={c} />;
    if (index === 1) return <path d={`M${cx} ${cy - 5} L${cx + 5} ${cy + 4.5} H${cx - 5} Z`} fill={c} />;
    return <path d={`M${cx} ${cy - 5.5} L${cx + 5.5} ${cy} L${cx} ${cy + 5.5} L${cx - 5.5} ${cy} Z`} fill={c} />;
  }
  if (iconSet === '3Symbols' || iconSet === '3Symbols2') {
    const stroke = iconSet === '3Symbols' ? '#181b20' : c;
    return (
      <g>
        {iconSet === '3Symbols' && <circle cx={cx} cy={cy} r="5.5" fill={c} />}
        {index === 2 ? (
          <path d={`M${cx - 3} ${cy} L${cx - 0.8} ${cy + 2.5} L${cx + 3} ${cy - 2.3}`} fill="none" stroke={stroke} strokeWidth="1.5" strokeLinecap="round" />
        ) : index === 1 ? (
          <path d={`M${cx} ${cy - 3} V${cy + 0.8} M${cx} ${cy + 2.8} V${cy + 3.1}`} fill="none" stroke={stroke} strokeWidth="1.5" strokeLinecap="round" />
        ) : (
          <path d={`M${cx - 2.5} ${cy - 2.5} L${cx + 2.5} ${cy + 2.5} M${cx + 2.5} ${cy - 2.5} L${cx - 2.5} ${cy + 2.5}`} fill="none" stroke={stroke} strokeWidth="1.5" strokeLinecap="round" />
        )}
      </g>
    );
  }
  if (iconSet === '3TrafficLights2') {
    return (
      <g>
        <rect x={cx - 5.5} y={cy - 5.5} width="11" height="11" fill="#3a404a" stroke="#8a929e" />
        <circle cx={cx} cy={cy} r="3.6" fill={c} />
      </g>
    );
  }
  if (iconSet === '3Stars') {
    const star = `M${cx} ${cy - 5.5} L${cx + 1.6} ${cy - 2.1} L${cx + 5.3} ${cy - 1.6} L${cx + 2.6} ${cy + 1} L${cx + 3.2} ${cy + 4.6} L${cx} ${cy + 2.9} L${cx - 3.2} ${cy + 4.6} L${cx - 2.6} ${cy + 1} L${cx - 5.3} ${cy - 1.6} L${cx - 1.6} ${cy - 2.1} Z`;
    return (
      <g>
        <path d={star} fill={index === 2 ? '#f0b429' : 'none'} stroke="#9aa2ad" strokeWidth="1" />
        {index === 1 && <path d={`M${cx} ${cy - 5.5} L${cx} ${cy + 2.9} L${cx - 3.2} ${cy + 4.6} L${cx - 2.6} ${cy + 1} L${cx - 5.3} ${cy - 1.6} L${cx - 1.6} ${cy - 2.1} Z`} fill="#f0b429" />}
      </g>
    );
  }
  if (iconSet === '4Rating' || iconSet === '5Rating') {
    const bars = iconSet === '4Rating' ? 4 : 5;
    const active = bars === 4 ? index + 1 : index;
    return (
      <g>
        {Array.from({ length: bars }, (_, b) => {
          const h = ((b + 1) / bars) * 9 + 1;
          return (
            <rect
              key={b}
              x={cx - 6 + b * 2.6}
              y={cy + 5 - h}
              width="1.8"
              height={h}
              fill={b < active ? '#4ea1ff' : '#4e5663'}
            />
          );
        })}
      </g>
    );
  }
  if (iconSet === '5Quarters') {
    return (
      <g>
        <circle cx={cx} cy={cy} r="5.2" fill="none" stroke="#9aa2ad" strokeWidth="1" />
        {index === 4 && <circle cx={cx} cy={cy} r="5" fill="#e6edf3" />}
        {index === 3 && <path d={`M${cx} ${cy} L${cx} ${cy - 5} A5 5 0 1 1 ${cx - 5} ${cy} Z`} fill="#e6edf3" />}
        {index === 2 && <path d={`M${cx} ${cy} L${cx} ${cy - 5} A5 5 0 0 1 ${cx} ${cy + 5} Z`} fill="#e6edf3" />}
        {index === 1 && <path d={`M${cx} ${cy} L${cx} ${cy - 5} A5 5 0 0 1 ${cx + 5} ${cy} Z`} fill="#e6edf3" />}
      </g>
    );
  }
  if (iconSet === '5Boxes') {
    const coords = [[cx - 4.5, cy - 4.5], [cx + 0.5, cy - 4.5], [cx - 4.5, cy + 0.5], [cx + 0.5, cy + 0.5]] as const;
    return (
      <g>
        {coords.map(([bx, by], b) => (
          <rect key={b} x={bx} y={by} width="4" height="4" fill={b < index ? '#4ea1ff' : '#4e5663'} />
        ))}
      </g>
    );
  }
  return <circle cx={cx} cy={cy} r="5" fill={c} />;
}

export function ConditionalIconSvg({
  iconSet,
  index,
  size = 16,
}: {
  readonly iconSet: IconSetName;
  readonly index: number;
  readonly size?: number;
}) {
  return (
    <svg width={size} height={size} viewBox="0 0 16 16" aria-hidden="true">
      <ConditionalIconShape iconSet={iconSet} index={index} />
    </svg>
  );
}

export function IconSetStrip({
  iconSet,
  reverse = false,
  lowToHigh = false,
  size = 16,
}: {
  readonly iconSet: IconSetName;
  readonly reverse?: boolean;
  readonly lowToHigh?: boolean;
  readonly size?: number;
}) {
  const count = iconSetCount(iconSet);
  const raw = Array.from({ length: count }, (_, i) => (lowToHigh ? i : count - 1 - i));
  const indices = reverse ? [...raw].reverse() : raw;
  return (
    <svg width={count * size} height={size} viewBox={`0 0 ${count * 16} 16`} aria-hidden="true">
      {indices.map((idx, pos) => (
        <ConditionalIconShape key={pos} iconSet={iconSet} index={idx} cx={pos * 16 + 8} cy={8} />
      ))}
    </svg>
  );
}
