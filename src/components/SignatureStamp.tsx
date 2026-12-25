import React from 'react';

interface SignatureStampProps {
  heading: string;
  name: string;
  roleLabel: string;
  dateLabel?: string;
  signatureUrl?: string;
  autoNote?: string;
  mode?: 'AUTO' | 'QR' | 'IMAGE';
}

function buildQrModules(seed: string, size = 21): boolean[][] {
  let h = 2166136261;
  for (let i = 0; i < seed.length; i++) {
    h ^= seed.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  const grid: boolean[][] = Array.from({ length: size }, () => Array(size).fill(false));

  const drawFinder = (r0: number, c0: number) => {
    for (let r = 0; r < 7; r++) {
      for (let c = 0; c < 7; c++) {
        const outer = r === 0 || r === 6 || c === 0 || c === 6;
        const inner = r >= 2 && r <= 4 && c >= 2 && c <= 4;
        grid[r0 + r][c0 + c] = outer || inner;
      }
    }
  };

  drawFinder(0, 0);
  drawFinder(0, size - 7);
  drawFinder(size - 7, 0);

  // Timing strips
  for (let i = 8; i < size - 8; i++) {
    grid[6][i] = i % 2 === 0;
    grid[i][6] = i % 2 === 0;
  }

  // Deterministic pseudo-random payload cells
  let x = h >>> 0;
  for (let r = 0; r < size; r++) {
    for (let c = 0; c < size; c++) {
      const inTopLeft = r < 8 && c < 8;
      const inTopRight = r < 8 && c >= size - 8;
      const inBottomLeft = r >= size - 8 && c < 8;
      const onTiming = r === 6 || c === 6;
      if (inTopLeft || inTopRight || inBottomLeft || onTiming) continue;
      x ^= x << 13;
      x ^= x >>> 17;
      x ^= x << 5;
      grid[r][c] = (x & 3) !== 0 ? (x & 1) === 1 : ((r + c) % 2 === 0);
    }
  }
  return grid;
}

export const SignatureStamp: React.FC<SignatureStampProps> = ({
  heading,
  name,
  roleLabel,
  dateLabel,
  signatureUrl,
  autoNote = 'Auto-approved via registered signature',
  mode = 'AUTO',
}) => {
  const displayName = (name || '-').trim().toUpperCase();
  const displayRole = roleLabel || 'Warehouse';
  const safeSignatureUrl = (() => {
    const raw = String(signatureUrl || '').trim();
    if (!raw) return '';
    if (/^data:image\/(png|jpeg|jpg|webp);base64,[A-Za-z0-9+/=]+$/i.test(raw)) return raw;
    if (/^(https:\/\/|\/[^/])/i.test(raw)) return raw;
    return '';
  })();
  const showImage = Boolean(safeSignatureUrl) && mode !== 'QR';
  const qrModules = React.useMemo(
    () => buildQrModules(`${displayName}|${displayRole}|${dateLabel || ''}`),
    [displayName, displayRole, dateLabel]
  );

  if (showImage && safeSignatureUrl) {
    return (
      <div className="flex flex-col items-center justify-between text-center px-2 py-1">
        <div className="text-[11px] font-bold text-slate-900 mb-1">{heading}</div>
        <div className="h-14 flex items-center justify-center my-0.5">
          <img
            src={safeSignatureUrl}
            alt={`TTD ${displayName}`}
            className="max-h-14 max-w-[140px] object-contain"
          />
        </div>
        <div className="text-[11px] font-extrabold text-slate-900 uppercase leading-tight underline underline-offset-2">
          {displayName}
        </div>
        <div className="text-[10px] font-bold text-slate-700 leading-tight mt-0.5">
          {displayRole}
        </div>
      </div>
    );
  }

  return (
    <div className="inline-flex flex-col items-start text-left border border-slate-200 rounded-lg px-2.5 py-2 bg-white max-w-[235px]">
      <div className="text-[10px] font-bold italic text-slate-800 mb-1">{heading}</div>
      <div className="flex items-start gap-2">
        <div className="flex flex-col items-center shrink-0">
          <svg
            width="52"
            height="52"
            viewBox="0 0 21 21"
            shapeRendering="crispEdges"
            className="bg-white border border-slate-200"
          >
            {qrModules.map((row, rIdx) =>
              row.map((on, cIdx) =>
                on ? <rect key={`${rIdx}-${cIdx}`} x={cIdx} y={rIdx} width="1" height="1" fill="#111827" /> : null
              )
            )}
          </svg>
          <span className="mt-1 inline-block px-2 py-0.5 rounded-full border border-lime-600 text-lime-700 font-bold text-[9px] leading-none">
            Approved
          </span>
        </div>
        <div className="min-w-0 leading-tight">
          <div className="text-[10px] text-slate-600 font-semibold">{displayRole}</div>
          <div className="text-[10px] font-extrabold text-slate-900 uppercase break-words mt-0.5">
            {displayName}
          </div>
          {dateLabel && (
            <div className="text-[9px] text-slate-500 font-mono mt-0.5">{dateLabel}</div>
          )}
          <div className="text-[9px] italic text-slate-500 mt-1 leading-snug">
            {autoNote}
          </div>
        </div>
      </div>
    </div>
  );
};
