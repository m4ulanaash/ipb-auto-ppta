import type React from 'react';

interface ScoreRingProps {
  score: number;
  size?: number;
  strokeWidth?: number;
  label?: string;
}

export const ScoreRing: React.FC<ScoreRingProps> = ({
  score,
  size = 128,
  strokeWidth = 8,
  label = 'Kepatuhan',
}) => {
  const clamped = Math.max(0, Math.min(100, Math.round(score)));
  const radius = (size - strokeWidth) / 2;
  const circumference = 2 * Math.PI * radius;
  const offset = circumference - (clamped / 100) * circumference;

  let strokeColor = '#E11D48';
  let textColor = 'text-rose-700';
  if (clamped >= 88) {
    strokeColor = '#0F766E';
    textColor = 'text-teal-700';
  } else if (clamped >= 72) {
    strokeColor = '#0F2B5B';
    textColor = 'text-[#0F2B5B]';
  } else if (clamped >= 50) {
    strokeColor = '#D97706';
    textColor = 'text-amber-700';
  }

  const isCompact = size <= 84;
  const scoreFontPx = isCompact
    ? Math.max(13, Math.round(size * 0.22))
    : Math.max(18, Math.round(size * 0.22));

  return (
    <div
      className="relative inline-flex shrink-0 flex-col items-center justify-center"
      style={{ width: size, height: size }}
    >
      <svg width={size} height={size} className="-rotate-90" role="img" aria-label={`Skor kepatuhan ${clamped}%`}>
        <title>Skor kepatuhan {clamped}%</title>
        <circle
          cx={size / 2}
          cy={size / 2}
          r={radius}
          fill="none"
          stroke="#E2E8F0"
          strokeWidth={strokeWidth}
        />
        <circle
          cx={size / 2}
          cy={size / 2}
          r={radius}
          fill="none"
          stroke={strokeColor}
          strokeWidth={strokeWidth}
          strokeDasharray={circumference}
          strokeDashoffset={offset}
          strokeLinecap="round"
          className="transition-all duration-700 ease-out"
        />
      </svg>
      <div className="absolute inset-0 flex flex-col items-center justify-center px-1 text-center">
        <span
          className={`font-extrabold leading-none tabular-nums tracking-tight ${textColor}`}
          style={{ fontSize: `${scoreFontPx}px` }}
        >
          {clamped}%
        </span>
        {!isCompact && label && (
          <span className="mt-1 text-[10px] font-semibold uppercase tracking-widest text-slate-400">
            {label}
          </span>
        )}
      </div>
    </div>
  );
};
