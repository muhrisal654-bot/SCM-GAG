import React, { useEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';

export interface DataListOption {
  value: string;
  label?: string;
  sublabel?: string;
}

interface DataListInputProps {
  value: string;
  onChange: (val: string) => void;
  options: DataListOption[];
  placeholder?: string;
  required?: boolean;
  disabled?: boolean;
  uppercase?: boolean;
  className?: string;
  showValidationIndicator?: boolean;
  validLabel?: string;
  invalidLabel?: string;
  emptyOptionsMessage?: string;
  onSelectOption?: (opt: DataListOption) => void;
}

export const DataListInput: React.FC<DataListInputProps> = ({
  value,
  onChange,
  options,
  placeholder = 'Ketik atau pilih...',
  required = false,
  disabled = false,
  uppercase = false,
  className = '',
  showValidationIndicator = false,
  validLabel,
  invalidLabel = 'Tidak ditemukan di Data Validasi',
  emptyOptionsMessage = 'Tidak ada data yang cocok.',
  onSelectOption,
}) => {
  const [open, setOpen] = useState(false);
  const [isFiltering, setIsFiltering] = useState(false);
  const [coords, setCoords] = useState<{ top: number; left: number; width: number }>({
    top: 0,
    left: 0,
    width: 240,
  });
  const wrapRef = useRef<HTMLDivElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);

  const updatePosition = () => {
    if (!wrapRef.current) return;
    const rect = wrapRef.current.getBoundingClientRect();
    setCoords({
      top: rect.bottom + 4,
      left: rect.left,
      width: Math.max(rect.width, 220),
    });
  };

  useEffect(() => {
    if (!open) return;
    updatePosition();
    const handleScrollOrResize = () => updatePosition();
    window.addEventListener('scroll', handleScrollOrResize, true);
    window.addEventListener('resize', handleScrollOrResize);
    return () => {
      window.removeEventListener('scroll', handleScrollOrResize, true);
      window.removeEventListener('resize', handleScrollOrResize);
    };
  }, [open]);

  useEffect(() => {
    const handleClickOutside = (e: MouseEvent) => {
      const target = e.target as Node;
      if (
        wrapRef.current &&
        !wrapRef.current.contains(target) &&
        (!menuRef.current || !menuRef.current.contains(target))
      ) {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  const exactMap = React.useMemo(() => {
    const map = new Map<string, DataListOption>();
    for (let i = 0; i < options.length; i++) {
      const o = options[i];
      const vk = o.value.toUpperCase();
      if (!map.has(vk)) map.set(vk, o);
      if (o.label) {
        const lk = o.label.toUpperCase();
        if (!map.has(lk)) map.set(lk, o);
      }
    }
    return map;
  }, [options]);

  const query = value.trim().toUpperCase();
  const exactMatch = query ? exactMap.get(query) : undefined;

  const filtered = React.useMemo(() => {
    if (!open || disabled) return [];
    const out: DataListOption[] = [];
    const limit = 25;
    if (!isFiltering || !query) {
      const max = Math.min(limit, options.length);
      for (let i = 0; i < max; i++) out.push(options[i]);
      return out;
    }
    for (let i = 0; i < options.length; i++) {
      const o = options[i];
      if (
        o.value.toUpperCase().includes(query) ||
        (o.label && o.label.toUpperCase().includes(query)) ||
        (o.sublabel && o.sublabel.toUpperCase().includes(query))
      ) {
        out.push(o);
        if (out.length >= limit) break;
      }
    }
    return out;
  }, [open, disabled, isFiltering, query, options]);

  const isLightMode = className.includes('bg-white') || className.includes('text-slate-900');

  return (
    <div ref={wrapRef} className="relative w-full">
      <div className="relative flex items-center">
        <input
          type="text"
          value={value}
          required={required}
          disabled={disabled}
          autoComplete="off"
          placeholder={placeholder}
          onFocus={() => {
            if (!disabled) {
              updatePosition();
              setIsFiltering(false);
              setOpen(true);
            }
          }}
          onChange={(e) => {
            const raw = e.target.value;
            onChange(uppercase ? raw.toUpperCase() : raw);
            updatePosition();
            setIsFiltering(true);
            setOpen(true);
          }}
          className={`w-full min-h-[42px] bg-white border rounded-md pl-3 pr-8 text-slate-900 font-medium focus:outline-none focus:border-[#0b6bcb] focus:ring-1 focus:ring-[#0b6bcb]/30 disabled:opacity-60 ${
            showValidationIndicator && query
              ? exactMatch
                ? 'border-emerald-500'
                : 'border-rose-500'
              : 'border-slate-300'
          } ${className}`}
        />
        <button
          type="button"
          tabIndex={-1}
          disabled={disabled}
          onClick={() => {
            if (!disabled) {
              updatePosition();
              setIsFiltering(false);
              setOpen((prev) => !prev);
            }
          }}
          aria-label="Toggle data list"
          className={`absolute right-1.5 min-h-[30px] min-w-[26px] flex items-center justify-center transition ${
            isLightMode
              ? 'text-slate-500 hover:text-slate-900'
              : 'text-slate-500 hover:text-amber-700'
          }`}
        >
          <svg className="w-3.5 h-3.5" fill="none" stroke="currentColor" strokeWidth="2.2" viewBox="0 0 24 24">
            <path strokeLinecap="round" strokeLinejoin="round" d="M19 9l-7 7-7-7" />
          </svg>
        </button>
      </div>

      {showValidationIndicator && query.length > 0 && (
        <div
          className={`mt-1 text-[11px] font-bold ${
            exactMatch ? 'text-emerald-700' : 'text-rose-700'
          }`}
        >
          {exactMatch
            ? `VALID — ${validLabel || exactMatch.label || exactMatch.value}`
            : invalidLabel}
        </div>
      )}

      {open &&
        !disabled &&
        createPortal(
          <div
            ref={menuRef}
            style={{
              position: 'fixed',
              top: coords.top,
              left: coords.left,
              width: coords.width,
            }}
            className="z-[90] bg-white border border-slate-300 rounded-xl shadow-md max-h-56 overflow-y-auto divide-y divide-slate-200"
          >
            {filtered.length === 0 ? (
              <div className="px-3.5 py-2.5 text-xs text-slate-500">{emptyOptionsMessage}</div>
            ) : (
              filtered.map((opt) => (
                <button
                  key={opt.value}
                  type="button"
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => {
                    onChange(opt.value);
                    onSelectOption?.(opt);
                    setIsFiltering(false);
                    setOpen(false);
                  }}
                  className="w-full text-left px-3.5 py-2.5 hover:bg-slate-200 flex items-center justify-between gap-2 transition"
                >
                  <div className="min-w-0">
                    <div className="text-xs font-extrabold text-slate-900 truncate">{opt.value}</div>
                    {opt.label && opt.label !== opt.value && (
                      <div className="text-[11px] text-slate-700 truncate">{opt.label}</div>
                    )}
                  </div>
                  {opt.sublabel && (
                    <div className="text-[10px] font-mono text-amber-700 shrink-0">{opt.sublabel}</div>
                  )}
                </button>
              ))
            )}
          </div>,
          document.body
        )}
    </div>
  );
};
