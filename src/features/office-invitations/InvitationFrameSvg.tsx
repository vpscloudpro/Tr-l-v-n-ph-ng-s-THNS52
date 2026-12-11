import React from 'react';
import type { InvitationFrameId, InvitationOrientation } from '../../types/office';

interface InvitationFrameSvgProps {
  frameId: InvitationFrameId;
  color: string;
  orientation?: InvitationOrientation;
}

export const InvitationFrameSvg: React.FC<InvitationFrameSvgProps> = ({
  frameId,
  color,
  orientation = 'portrait',
}) => {
  if (frameId === 'none') return null;

  // Match exact DIN paper aspect ratio (1 : 1.414) so strokes, circles, and 45° corners never stretch
  const w = orientation === 'landscape' ? 1414 : 1000;
  const h = orientation === 'landscape' ? 1000 : 1414;
  const m = 42;
  const m2 = 58;
  const cut = 50;
  const tick = 74;

  return (
    <svg
      aria-hidden="true"
      viewBox={`0 0 ${w} ${h}`}
      preserveAspectRatio="xMidYMid meet"
      className="pointer-events-none absolute inset-0 h-full w-full"
    >
      {frameId === 'classic-double' && (
        <g fill="none" stroke={color}>
          <rect x={m} y={m} width={w - m * 2} height={h - m * 2} strokeWidth="6" />
          <rect x={m2} y={m2} width={w - m2 * 2} height={h - m2 * 2} strokeWidth="2.5" />
        </g>
      )}

      {frameId === 'modern-minimal' && (
        <g fill="none" stroke={color}>
          <rect x={m} y={m} width={w - m * 2} height={h - m * 2} strokeWidth="3" />
          <path d={`M${m} ${m + tick} V${m} H${m + tick}`} strokeWidth="9" />
          <path d={`M${w - m} ${h - m - tick} V${h - m} H${w - m - tick}`} strokeWidth="9" />
        </g>
      )}

      {frameId === 'trong-dong-corner' && (
        <g fill="none" stroke={color}>
          <rect x={m} y={m} width={w - m * 2} height={h - m * 2} strokeWidth="5.5" />
          <rect
            x={m2 + 2}
            y={m2 + 2}
            width={w - (m2 + 2) * 2}
            height={h - (m2 + 2) * 2}
            strokeWidth="2.5"
            strokeDasharray="14 8"
          />
          <path
            d={`M${m} ${m + 84} V${m} H${m + 84} M${m + 24} ${m + 64} V${m + 24} H${m + 64}`}
            strokeWidth="5"
          />
          <path
            d={`M${w - m} ${m + 84} V${m} H${w - m - 84} M${w - m - 24} ${m + 64} V${m + 24} H${w - m - 64}`}
            strokeWidth="5"
          />
          <path
            d={`M${m} ${h - m - 84} V${h - m} H${m + 84} M${m + 24} ${h - m - 64} V${h - m - 24} H${m + 64}`}
            strokeWidth="5"
          />
          <path
            d={`M${w - m} ${h - m - 84} V${h - m} H${w - m - 84} M${w - m - 24} ${h - m - 64} V${h - m - 24} H${w - m - 64}`}
            strokeWidth="5"
          />
        </g>
      )}

      {frameId === 'royal-ornate' && (
        <g fill="none" stroke={color}>
          <rect x={m} y={m} width={w - m * 2} height={h - m * 2} strokeWidth="6" />
          <rect x={m2} y={m2} width={w - m2 * 2} height={h - m2 * 2} strokeWidth="2.5" />
          {[
            [m2, m2],
            [w - m2, m2],
            [m2, h - m2],
            [w - m2, h - m2],
          ].map(([cx, cy], idx) => (
            <React.Fragment key={idx}>
              <circle cx={cx} cy={cy} r="18" strokeWidth="3" />
              <circle cx={cx} cy={cy} r="7" fill={color} />
            </React.Fragment>
          ))}
        </g>
      )}

      {frameId === 'festive-gold' && (
        <g fill="none" stroke={color}>
          <polygon
            points={`${m + cut},${m} ${w - m - cut},${m} ${w - m},${m + cut} ${w - m},${h - m - cut} ${w - m - cut},${h - m} ${m + cut},${h - m} ${m},${h - m - cut} ${m},${m + cut}`}
            strokeWidth="5.5"
          />
          <polygon
            points={`${m2 + cut - 4},${m2} ${w - m2 - cut + 4},${m2} ${w - m2},${m2 + cut - 4} ${w - m2},${h - m2 - cut + 4} ${w - m2 - cut + 4},${h - m2} ${m2 + cut - 4},${h - m2} ${m2},${h - m2 - cut + 4} ${m2},${m2 + cut - 4}`}
            strokeWidth="2.5"
          />
        </g>
      )}
    </svg>
  );
};
