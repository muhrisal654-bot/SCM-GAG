import React, { useState, useRef, useEffect } from 'react';

interface Option {
  value: string;
  label: string;
}

interface MultiSelectDropdownProps {
  label: string;
  options: Option[];
  selectedValues: string[];
  onChange: (values: string[]) => void;
  placeholder?: string;
}

export const MultiSelectDropdown: React.FC<MultiSelectDropdownProps> = ({
  label,
  options,
  selectedValues,
  onChange,
  placeholder = 'Pilih...',
}) => {
  const [isOpen, setIsOpen] = useState(false);
  const containerRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const handleClickOutside = (e: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        setIsOpen(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  const isAll = selectedValues.length === 0 || selectedValues.includes('ALL');

  const handleToggle = (val: string) => {
    if (val === 'ALL') {
      onChange([]);
      return;
    }
    if (selectedValues.includes(val)) {
      const next = selectedValues.filter((v) => v !== val);
      onChange(next);
    } else {
      onChange([...selectedValues.filter((v) => v !== 'ALL'), val]);
    }
  };

  const displayText = isAll
    ? `ALL (${label})`
    : `${selectedValues.length} dipilih`;

  return (
    <div className="relative" ref={containerRef}>
      <label className="block text-[11px] font-bold text-slate-400 mb-1">{label}</label>
      <button
        type="button"
        onClick={() => setIsOpen(!isOpen)}
        className="w-full min-h-[40px] bg-[#1e293b] border border-slate-700 rounded-xl px-3 py-2 text-xs text-white font-semibold flex items-center justify-between text-left"
      >
        <span className="truncate">{displayText}</span>
        <svg className={`w-4 h-4 text-slate-400 transition-transform ${isOpen ? 'rotate-180' : ''}`} fill="none" stroke="currentColor" viewBox="0 0 24 24">
          <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M19 9l-7 7-7-7" />
        </svg>
      </button>

      {isOpen && (
        <div className="absolute z-30 mt-1 w-full bg-[#0f172a] border border-slate-700 rounded-xl shadow-2xl max-h-60 overflow-y-auto p-2 space-y-1">
          <label className="flex items-center gap-2 px-2 py-1.5 rounded-lg hover:bg-slate-800 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={isAll}
              onChange={() => handleToggle('ALL')}
              className="rounded accent-emerald-500 w-3.5 h-3.5"
            />
            <span className="text-xs font-extrabold text-yellow-400">ALL ({label})</span>
          </label>
          {options.map((opt) => {
            const checked = selectedValues.includes(opt.value);
            return (
              <label
                key={opt.value}
                className="flex items-center gap-2 px-2 py-1.5 rounded-lg hover:bg-slate-800 cursor-pointer select-none"
              >
                <input
                  type="checkbox"
                  checked={checked}
                  onChange={() => handleToggle(opt.value)}
                  className="rounded accent-emerald-500 w-3.5 h-3.5"
                />
                <span className="text-xs text-slate-200">{opt.label || opt.value}</span>
              </label>
            );
          })}
        </div>
      )}
    </div>
  );
};
