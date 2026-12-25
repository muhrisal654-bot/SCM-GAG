import React, { useId, useMemo } from 'react';
import { SMA_LOGO_URL, formatIDR } from '../data/defaults';
import type { ComputedTankRow, FuelAnalytics } from '../utils/fuelEngine';
import { STANDARD_GAG_TANK_CAPACITIES, STANDARD_GAG_TANK_CODES } from '../utils/fuelEngine';

interface FuelStockOnHandBoardProps {
  analytics: FuelAnalytics;
  minReadinessDays: number;
  reportMonth?: string;
  selectedTankCode?: string;
  onSelectTank?: (tankCode: string) => void;
}

const fmtInt = (n: number): string => {
  const v = Math.round(Number(n) || 0);
  if (v <= 0) return '-';
  return v.toLocaleString('id-ID');
};

const fmtIntZero = (n: number): string => {
  return Math.round(Number(n) || 0).toLocaleString('id-ID');
};

export const FuelStockOnHandBoard: React.FC<FuelStockOnHandBoardProps> = ({
  analytics,
  minReadinessDays,
  reportMonth,
  selectedTankCode,
  onSelectTank,
}) => {
  const uid = useId().replace(/[^a-zA-Z0-9]/g, '');

  const orderedTanks: ComputedTankRow[] = useMemo(() => {
    const map = new Map<string, ComputedTankRow>();
    for (const t of analytics.tanks) {
      map.set(String(t.tankCode || '').toUpperCase(), t);
    }
    const base = STANDARD_GAG_TANK_CODES.map((code) => {
      const existing = map.get(code);
      if (existing) {
        map.delete(code);
        return existing;
      }
      const cap = STANDARD_GAG_TANK_CAPACITIES[code] || 30000;
      return {
        tankCode: code,
        tankName: code.startsWith('GFT') ? `Fuel Truck ${code}` : `Storage Tank ${code}`,
        location: code.startsWith('GFT') ? 'MOBILE / FIELD' : 'FUEL STATION GAG',
        capacityL: cap,
        sohL: 0,
        deadStockL: 0,
        usableL: 0,
        emptyStorageL: cap,
        utilizationPct: 0,
        sohValue: 0,
        status: 'INACTIVE' as const,
      };
    });
    // Append any non-standard custom tanks at the end
    return [...base, ...Array.from(map.values())];
  }, [analytics.tanks]);

  const reversedTanks = useMemo(() => [...orderedTanks].reverse(), [orderedTanks]);

  const maxCap = useMemo(
    () => Math.max(50000, ...orderedTanks.map((t) => Number(t.capacityL) || 0)),
    [orderedTanks]
  );

  const maxUsable = useMemo(
    () => Math.max(1, ...orderedTanks.map((t) => Number(t.usableL) || 0)),
    [orderedTanks]
  );

  const maxDead = useMemo(
    () => Math.max(1, ...orderedTanks.map((t) => Number(t.deadStockL) || 0)),
    [orderedTanks]
  );

  const headerDateLabel = useMemo(() => {
    const now = new Date();
    try {
      const d =
        reportMonth && /^\d{4}-\d{2}$/.test(reportMonth) && reportMonth !== now.toISOString().slice(0, 7)
          ? new Date(`${reportMonth}-01T00:00:00`)
          : now;
      return d.toLocaleDateString('en-GB', {
        weekday: 'long',
        day: '2-digit',
        month: 'long',
        year: 'numeric',
      });
    } catch {
      return now.toISOString().slice(0, 10);
    }
  }, [reportMonth]);

  const isLowReadiness = analytics.readinessDays < (Number(minReadinessDays) || 7);
  const formattedReadiness = (Number(analytics.readinessDays) || 0).toLocaleString('id-ID', {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1,
  });

  const totalSoh = Math.max(0, analytics.totalSohL);
  const deadPctOfSoh = totalSoh > 0 ? Math.min(85, Math.max(12, (analytics.totalDeadStockL / totalSoh) * 100)) : 25;
  const usablePctOfSoh = totalSoh > 0 ? Math.max(15, 100 - deadPctOfSoh) : 75;

  // Compute cylinder stacked geometry inside 96 x 240 viewBox
  const cylTopY = 22;
  const cylBotY = 218;
  const cylTotalH = cylBotY - cylTopY;
  const deadH = (deadPctOfSoh / 100) * cylTotalH;
  const usableH = (usablePctOfSoh / 100) * cylTotalH;
  const splitY = cylTopY + usableH;

  return (
    <div className="bg-white border-2 border-[#262626] rounded-md p-3 sm:p-4 text-[#1e293b] shadow-xs overflow-x-auto">
      <div className="min-w-[1060px] space-y-3">
        {/* TOP HEADER STRIP: LOGO | TITLE | DATE BADGE */}
        <div className="flex items-start justify-between gap-4">
          <div className="flex items-center gap-2.5 shrink-0">
            <img
              src={SMA_LOGO_URL}
              alt="PT Samudera Mulia Abadi"
              referrerPolicy="no-referrer"
              className="h-12 w-auto object-contain"
            />
          </div>
          <div className="pt-1 text-center">
            <h3 className="inline-block text-2xl sm:text-[26px] font-medium tracking-wider text-[#525252] border-b-2 border-[#525252] px-2 leading-tight">
              STOCK ON HAND
            </h3>
          </div>
          <div className="shrink-0">
            <div className="bg-[#595959] text-white text-xs sm:text-[13px] font-bold px-4 py-1 tracking-wide whitespace-nowrap">
              {headerDateLabel}
            </div>
          </div>
        </div>

        {/* UPPER MAIN SECTION: 3 LEFT CAPACITY BOXES + 15 TANK 3D CHART & TABLE */}
        <div className="grid grid-cols-[190px_minmax(0,1fr)] gap-3 items-stretch">
          {/* LEFT 3 STORAGE CAPACITY KPI BOXES */}
          <div className="flex flex-col justify-center gap-3.5 py-2 tabular-nums">
            <div>
              <div className="border border-[#a3a3a3] bg-white px-2 py-1 text-center text-[11px] font-bold tracking-tight text-[#111827]">
                TOTAL STORAGE CAPACITY
              </div>
              <div className="bg-[#1b487b] text-white px-3 py-1.5 flex items-baseline gap-2.5 font-extrabold text-[13px]">
                <span>{fmtIntZero(analytics.totalCapacityL)}</span>
                <span className="text-[11px] font-bold">LITER</span>
              </div>
            </div>

            <div>
              <div className="border border-[#a3a3a3] bg-white px-2 py-1 text-center text-[11px] font-bold tracking-tight text-[#111827]">
                AVAILABLE STORAGE CAPACITY
              </div>
              <div className="bg-[#1b487b] text-white px-3 py-1.5 flex items-baseline gap-2.5 font-extrabold text-[13px]">
                <span>{fmtIntZero(analytics.availableCapacityL)}</span>
                <span className="text-[11px] font-bold">LITER</span>
              </div>
            </div>

            <div>
              <div className="border border-[#a3a3a3] bg-white px-2 py-1 text-center text-[11px] font-bold tracking-tight text-[#111827]">
                AVAILABLE EMPTY STORAGE
              </div>
              <div className="bg-[#1b487b] text-white px-3 py-1.5 flex items-baseline gap-2.5 font-extrabold text-[13px]">
                <span>{fmtIntZero(analytics.availableEmptyStorageL)}</span>
                <span className="text-[11px] font-bold">LITER</span>
              </div>
            </div>
          </div>

          {/* RIGHT 15 PROPORTIONAL 3D TANKS + ALIGNED MATRIX TABLE */}
          <div className="overflow-hidden">
            {/* 15 3D CYLINDRICAL TANKS */}
            <div
              className="grid items-end pl-[104px]"
              style={{
                gridTemplateColumns: `repeat(${orderedTanks.length}, minmax(0, 1fr))`,
              }}
            >
              {orderedTanks.map((tank) => {
                const cap = Math.max(1, tank.capacityL);
                const tankHeightPct = Math.max(24, (cap / maxCap) * 100);
                const sohRatio = Math.min(1, Math.max(0, tank.sohL / cap));
                const bodyTop = 10;
                const bodyBot = 148;
                const bodyH = bodyBot - bodyTop;
                const fillH = sohRatio > 0 ? Math.max(7, sohRatio * bodyH) : 0;
                const fillTop = bodyBot - fillH;
                const isSelected = selectedTankCode === tank.tankCode;

                return (
                  <button
                    key={tank.tankCode}
                    type="button"
                    onClick={() => onSelectTank?.(tank.tankCode)}
                    title={`${tank.tankCode} (${tank.status}) · Cap ${fmtIntZero(tank.capacityL)} L · SOH ${fmtIntZero(tank.sohL)} L · Empty ${fmtIntZero(tank.emptyStorageL)} L`}
                    className={`group relative h-[196px] border-l border-slate-200/80 last:border-r flex items-end justify-center px-0.5 pb-0.5 focus:outline-none ${
                      isSelected ? 'bg-sky-50/70' : 'hover:bg-slate-50/70'
                    }`}
                  >
                    <svg
                      viewBox="0 0 64 160"
                      preserveAspectRatio="none"
                      className="w-full drop-shadow-[1px_1px_1px_rgba(0,0,0,0.16)]"
                      style={{ height: `${tankHeightPct}%` }}
                    >
                      <defs>
                        <linearGradient id={`${uid}_w_${tank.tankCode}`} x1="0" y1="0" x2="1" y2="0">
                          <stop offset="0%" stopColor="#bfbfbf" />
                          <stop offset="28%" stopColor="#f5f5f5" />
                          <stop offset="68%" stopColor="#ffffff" />
                          <stop offset="100%" stopColor="#b0b0b0" />
                        </linearGradient>
                        <linearGradient id={`${uid}_b_${tank.tankCode}`} x1="0" y1="0" x2="1" y2="0">
                          <stop offset="0%" stopColor="#14325c" />
                          <stop offset="32%" stopColor="#265999" />
                          <stop offset="68%" stopColor="#2f66aa" />
                          <stop offset="100%" stopColor="#112b50" />
                        </linearGradient>
                      </defs>

                      {/* Empty upper cylinder body */}
                      <path
                        d={`M 3,${bodyTop} L 3,${bodyBot} A 29 7.5 0 0 0 61,${bodyBot} L 61,${bodyTop} Z`}
                        fill={`url(#${uid}_w_${tank.tankCode})`}
                        stroke={tank.status === 'ACTIVE' ? '#9ca3af' : '#cbd5e1'}
                        strokeWidth="0.6"
                      />
                      {/* Top cap ellipse */}
                      <ellipse
                        cx="32"
                        cy={bodyTop}
                        rx="29"
                        ry="7.5"
                        fill="#a3a3a3"
                        stroke="#8c8c8c"
                        strokeWidth="0.6"
                      />

                      {/* Filled SOH liquid body */}
                      {fillH > 0 && (
                        <g>
                          <path
                            d={`M 3,${fillTop} L 3,${bodyBot} A 29 7.5 0 0 0 61,${bodyBot} L 61,${fillTop} Z`}
                            fill={`url(#${uid}_b_${tank.tankCode})`}
                          />
                          <ellipse cx="32" cy={fillTop} rx="29" ry="7.2" fill="#32639f" />
                          <ellipse cx="32" cy={bodyBot} rx="29" ry="7.2" fill="#12315b" opacity="0.35" />
                        </g>
                      )}
                    </svg>
                  </button>
                );
              })}
            </div>

            {/* ALIGNED MATRIX ROWS: TANK LABEL + CAP | EMPTY STORAGE | STOCK ON HAND */}
            <div className="border border-[#d1d5db] text-[10px] tabular-nums">
              {/* Row 1: Tank header */}
              <div
                className="grid bg-[#f3f4f6] border-b border-[#d1d5db] pl-[104px]"
                style={{ gridTemplateColumns: `repeat(${orderedTanks.length}, minmax(0, 1fr))` }}
              >
                {orderedTanks.map((tank) => (
                  <div
                    key={tank.tankCode}
                    className={`border-l border-[#d1d5db] py-1 px-0.5 text-center leading-tight font-semibold text-[#374151] ${
                      tank.status !== 'ACTIVE' ? 'opacity-85' : ''
                    }`}
                  >
                    <div>{tank.tankCode} -</div>
                    <div>CAP. {Math.round((tank.capacityL || 0) / 1000)}KL</div>
                  </div>
                ))}
              </div>

              {/* Row 2: EMPTY STORAGE */}
              <div
                className="grid border-b border-[#d1d5db] bg-white relative"
                style={{
                  gridTemplateColumns: `104px repeat(${orderedTanks.length}, minmax(0, 1fr))`,
                }}
              >
                <div className="px-1.5 py-1 font-semibold text-[#525252] flex items-center justify-end text-right text-[9.5px] tracking-tight">
                  EMPTY STORAGE
                </div>
                {orderedTanks.map((tank) => (
                  <div
                    key={tank.tankCode}
                    className="border-l border-[#e5e7eb] py-1 px-0.5 text-center font-medium text-[#374151]"
                  >
                    {fmtInt(tank.emptyStorageL)}
                  </div>
                ))}
              </div>

              {/* Row 3: STOCK ON HAND */}
              <div
                className="grid bg-white"
                style={{
                  gridTemplateColumns: `104px repeat(${orderedTanks.length}, minmax(0, 1fr))`,
                }}
              >
                <div className="px-1.5 py-1 font-semibold text-[#525252] flex items-center justify-end gap-1 text-right text-[9.5px] tracking-tight">
                  <span className="inline-block w-2 h-2 bg-[#1b487b] shrink-0" />
                  <span>STOCK ON HAND</span>
                </div>
                {orderedTanks.map((tank) => (
                  <div
                    key={tank.tankCode}
                    className="border-l border-[#e5e7eb] py-1 px-0.5 text-center font-semibold text-[#111827]"
                  >
                    {fmtInt(tank.sohL)}
                  </div>
                ))}
              </div>
            </div>
          </div>
        </div>

        {/* BOTTOM SPLIT SECTION */}
        <div className="grid grid-cols-[310px_minmax(0,1fr)] gap-4 items-stretch pt-1">
          {/* BOTTOM-LEFT: KPI SUMMARY PILL CARD + SOH VALUE PILL CARD */}
          <div className="flex flex-col justify-between gap-3">
            <div className="rounded-[28px] border border-[#595959] bg-white px-5 py-4 shadow-[0_3px_6px_rgba(0,0,0,0.18)] space-y-3 tabular-nums">
              <div className="grid grid-cols-[120px_92px_42px] items-center gap-2">
                <span className="text-[12px] font-bold text-[#111827] text-center leading-tight">
                  TOTAL STOCK ON HAND
                </span>
                <div className="bg-[#d9d9d9] px-2.5 py-1 text-right text-[15px] font-extrabold text-[#111827]">
                  {fmtIntZero(analytics.totalSohL)}
                </div>
                <span className="text-[11px] font-bold text-[#111827]">LITER</span>
              </div>

              <div className="grid grid-cols-[120px_92px_42px] items-center gap-2">
                <span className="text-[11.5px] font-medium text-[#111827] text-center">
                  AVG DAILY
                </span>
                <div className="bg-[#d9d9d9] px-2.5 py-1 text-right text-[15px] font-extrabold text-[#111827]">
                  {fmtIntZero(analytics.avgDailyL)}
                </div>
                <span className="text-[11px] font-bold text-[#111827]">LITER</span>
              </div>

              <div className="grid grid-cols-[120px_92px_42px] items-center gap-2">
                <span className="text-[11px] font-medium text-[#111827] text-center leading-tight">
                  AVG 7 BIGGEST CONSUMPTION
                </span>
                <div className="bg-[#d9d9d9] px-2.5 py-1 text-right text-[15px] font-extrabold text-[#111827]">
                  {fmtIntZero(analytics.avg7BiggestL)}
                </div>
                <span className="text-[11px] font-bold text-[#111827]">LITER</span>
              </div>

              <div className="grid grid-cols-[120px_92px_42px] items-center gap-2 pt-0.5">
                <span className="text-[13px] font-extrabold text-[#111827] text-center">
                  READINESS
                </span>
                <div
                  className={`px-2.5 py-1 text-right text-[16px] font-extrabold text-white ${
                    isLowReadiness ? 'bg-[#c00000]' : 'bg-[#15803d]'
                  }`}
                >
                  {formattedReadiness}
                </div>
                <span className="text-[11px] font-bold text-[#111827]">DAY</span>
              </div>
            </div>

            <div className="rounded-[18px] border border-[#595959] bg-white px-5 py-2.5 shadow-[0_3px_6px_rgba(0,0,0,0.18)] text-center tabular-nums">
              <div className="text-[11.5px] font-bold text-[#111827] tracking-tight">
                SOH VALUE (LAST GR PRICE)
              </div>
              <div className="mt-1 flex items-baseline justify-center gap-3 text-[21px] font-black text-[#111827]">
                <span>{formatIDR(analytics.totalSohValue)}</span>
              </div>
            </div>
          </div>

          {/* BOTTOM-RIGHT: 3D STACKED CYLINDER + USABLE STOCK (GREEN) + DEAD STOCK (NAVY) */}
          <div className="rounded-[28px] border border-[#595959] bg-white p-3.5 shadow-[0_3px_6px_rgba(0,0,0,0.18)] grid grid-cols-[118px_1fr_1fr] gap-2.5 items-stretch tabular-nums">
            {/* 3D STACKED USABLE (GREEN) + DEAD STOCK (BLUE) CYLINDER */}
            <div className="flex items-center justify-center px-1">
              <svg viewBox="0 0 110 245" className="w-full h-[258px]">
                <defs>
                  <linearGradient id={`${uid}_greenCyl`} x1="0" y1="0" x2="1" y2="0">
                    <stop offset="0%" stopColor="#3f6224" />
                    <stop offset="35%" stopColor="#5d8c37" />
                    <stop offset="72%" stopColor="#65973d" />
                    <stop offset="100%" stopColor="#36551e" />
                  </linearGradient>
                  <linearGradient id={`${uid}_blueCyl`} x1="0" y1="0" x2="1" y2="0">
                    <stop offset="0%" stopColor="#12325a" />
                    <stop offset="35%" stopColor="#20528c" />
                    <stop offset="72%" stopColor="#245c9c" />
                    <stop offset="100%" stopColor="#0f2a4c" />
                  </linearGradient>
                </defs>

                {/* Bottom Dead Stock navy segment */}
                <path
                  d={`M 8,${splitY} L 8,${cylBotY} A 47 13 0 0 0 102,${cylBotY} L 102,${splitY} Z`}
                  fill={`url(#${uid}_blueCyl)`}
                />
                <ellipse cx="55" cy={cylBotY} rx="47" ry="13" fill="#102b4e" opacity="0.55" />

                {/* Top Usable Stock green segment */}
                <path
                  d={`M 8,${cylTopY} L 8,${splitY} A 47 13 0 0 0 102,${splitY} L 102,${cylTopY} Z`}
                  fill={`url(#${uid}_greenCyl)`}
                />
                <ellipse cx="55" cy={cylTopY} rx="47" ry="13" fill="#5e8c37" />

                {/* Value Labels centered inside segments */}
                <text
                  x="50"
                  y={cylTopY + usableH * 0.56}
                  textAnchor="middle"
                  fontSize="13.5"
                  fontWeight="800"
                  fill="#ffffff"
                >
                  {fmtIntZero(analytics.totalUsableL)}
                </text>
                <text
                  x="50"
                  y={splitY + deadH * 0.62}
                  textAnchor="middle"
                  fontSize="13"
                  fontWeight="800"
                  fill="#ffffff"
                >
                  {fmtIntZero(analytics.totalDeadStockL)}
                </text>
              </svg>
            </div>

            {/* MIDDLE PANEL: USABLE STOCK (L) — REVERSED GCT14..GCT01 GREEN BARS */}
            <div className="bg-[#bfbfbf] rounded-md p-2 flex flex-col">
              <div className="flex justify-center mb-2">
                <span className="bg-[#548235] text-white text-[11px] font-bold px-2.5 py-0.5 rounded-xs shadow-xs">
                  USABLE STOCK (L)
                </span>
              </div>
              <div className="flex-1 flex flex-col justify-between gap-[3px]">
                {reversedTanks.map((tank) => {
                  const pct = tank.usableL > 0 ? Math.max(2, (tank.usableL / maxUsable) * 100) : 0;
                  return (
                    <div key={tank.tankCode} className="grid grid-cols-[88px_1fr] items-center gap-1.5 text-[9.5px] leading-none">
                      <span className="font-bold text-[#1f2937] truncate">
                        {tank.tankCode} - CAP. {Math.round((tank.capacityL || 0) / 1000)}KL
                      </span>
                      <div className="flex items-center gap-1.5 min-w-0">
                        <div className="flex-1 h-[10px] flex items-center min-w-0">
                          {pct > 0 && (
                            <div
                              className="h-full bg-[#548235] shadow-[1px_1px_1px_rgba(0,0,0,0.22)] rounded-[1px]"
                              style={{ width: `${Math.min(82, pct * 0.82)}%` }}
                            />
                          )}
                          <span className="ml-1 font-bold text-[#111827] whitespace-nowrap">
                            {fmtInt(tank.usableL)}
                          </span>
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* RIGHT PANEL: DEAD STOCK / UNPUMPABLE (L) — FORWARD GCT01..GCT14 NAVY BARS */}
            <div className="bg-[#bfbfbf] rounded-md p-2 flex flex-col">
              <div className="flex justify-center mb-2">
                <span className="bg-[#164173] text-white text-[11px] font-bold px-2.5 py-0.5 rounded-xs shadow-xs">
                  DEAD STOCK / UNPUMPABLE (L)
                </span>
              </div>
              <div className="flex-1 flex flex-col justify-between gap-[3px]">
                {orderedTanks.map((tank) => {
                  const pct = tank.deadStockL > 0 ? Math.max(12, (tank.deadStockL / maxDead) * 100) : 0;
                  return (
                    <div key={tank.tankCode} className="grid grid-cols-[88px_1fr] items-center gap-1.5 text-[9.5px] leading-none">
                      <span className="font-bold text-[#1f2937] truncate">
                        {tank.tankCode} - CAP. {Math.round((tank.capacityL || 0) / 1000)}KL
                      </span>
                      <div className="flex items-center min-w-0">
                        {tank.deadStockL > 0 ? (
                          <div
                            className="h-[11px] bg-[#164173] shadow-[1px_1px_1px_rgba(0,0,0,0.25)] rounded-[1px] flex items-center justify-end px-1 text-white font-bold text-[8.5px]"
                            style={{ width: `${Math.max(22, pct)}%` }}
                          >
                            {fmtIntZero(tank.deadStockL)}
                          </div>
                        ) : (
                          <div className="h-[11px] bg-[#164173] px-1.5 flex items-center justify-center text-white font-bold text-[8.5px] rounded-[1px]">
                            -
                          </div>
                        )}
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
