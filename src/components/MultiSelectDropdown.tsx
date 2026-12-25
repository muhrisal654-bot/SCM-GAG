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

  const displayText = isAll ? `All` : `${selectedValues.length} dipilih`;

  return (
    <div className="relative" ref={containerRef}>
      <label className="block text-[11px] font-semibold text-slate-600 mb-1">{label}</label>
      <button
        type="button"
        onClick={() => setIsOpen(!isOpen)}
        className="w-full min-h-[38px] bg-white hover:bg-slate-50 border border-slate-300 rounded-md px-3 py-1.5 text-xs text-slate-800 font-medium flex items-center justify-between text-left focus:outline-none focus:border-[#0b6bcb] focus:ring-1 focus:ring-[#0b6bcb]/30 transition"
      >
        <span className="truncate">{displayText}</span>
        <svg
          className={`w-4 h-4 text-slate-500 transition-transform shrink-0 ${isOpen ? 'rotate-180' : ''}`}
          fill="none"
          stroke="currentColor"
          viewBox="0 0 24 24"
        >
          <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M19 9l-7 7-7-7" />
        </svg>
      </button>

      {isOpen && (
        <div className="absolute z-30 mt-1 w-full bg-white border border-slate-200 rounded-md shadow-lg max-h-60 overflow-y-auto p-1.5 space-y-0.5">
          <label className="flex items-center gap-2 px-2 py-1.5 rounded hover:bg-slate-100 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={isAll}
              onChange={() => handleToggle('ALL')}
              className="rounded accent-[#0b6bcb] w-3.5 h-3.5"
            />
            <span className="text-xs font-semibold text-[#0b6bcb]">All ({label})</span>
          </label>
          {options.map((opt) => {
            const checked = selectedValues.includes(opt.value);
            return (
              <label
                key={opt.value}
                className="flex items-center gap-2 px-2 py-1.5 rounded hover:bg-slate-100 cursor-pointer select-none"
              >
                <input
                  type="checkbox"
                  checked={checked}
                  onChange={() => handleToggle(opt.value)}
                  className="rounded accent-[#0b6bcb] w-3.5 h-3.5"
                />
                <span className="text-xs text-slate-700">{opt.label || opt.value}</span>
              </label>
            );
          })}
        </div>
      )}
    </div>
  );
};
