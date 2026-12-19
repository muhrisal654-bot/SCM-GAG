import React, { useMemo } from 'react';
import type { Equipment } from '../types/warehouse';
import { DataListInput, type DataListOption } from './DataListInput';

interface EquipmentSelectorProps {
  value: string;
  onChange: (val: string) => void;
  onSelectEquipment?: (eq: Equipment) => void;
  masterEquip: Equipment[];
  disabled?: boolean;
  required?: boolean;
  placeholder?: string;
}

export const EquipmentSelector: React.FC<EquipmentSelectorProps> = ({
  value,
  onChange,
  onSelectEquipment,
  masterEquip,
  disabled = false,
  required = false,
  placeholder = 'Ketik atau pilih Unit / Equipment...',
}) => {
  const equipOptions: DataListOption[] = useMemo(
    () =>
      masterEquip.map((e) => ({
        value: e.unitNo || e.code,
        label: [e.model || 'HEAVY UNIT', e.newEqNo ? `New: ${e.newEqNo}` : '']
          .filter(Boolean)
          .join(' · '),
        sublabel: [e.oracleNumber ? `Oracle: ${e.oracleNumber}` : '', e.dept || '']
          .filter(Boolean)
          .join(' · '),
      })),
    [masterEquip]
  );

  const matchedEquip = useMemo(() => {
    const k = value.trim().toUpperCase();
    if (!k) return null;
    return masterEquip.find(
      (e) =>
        (e.unitNo && e.unitNo.toUpperCase() === k) ||
        (e.code && e.code.toUpperCase() === k) ||
        (e.newEqNo && e.newEqNo.toUpperCase() === k) ||
        (e.oracleNumber && e.oracleNumber.toUpperCase() === k)
    );
  }, [value, masterEquip]);

  const handleChange = (newVal: string) => {
    onChange(newVal);
    const k = newVal.trim().toUpperCase();
    const found = masterEquip.find(
      (e) =>
        (e.unitNo && e.unitNo.toUpperCase() === k) ||
        (e.code && e.code.toUpperCase() === k) ||
        (e.newEqNo && e.newEqNo.toUpperCase() === k) ||
        (e.oracleNumber && e.oracleNumber.toUpperCase() === k)
    );
    if (found && onSelectEquipment) {
      onSelectEquipment(found);
    }
  };

  return (
    <div className="space-y-1.5">
      <DataListInput
        value={value}
        onChange={handleChange}
        options={equipOptions}
        required={required}
        disabled={disabled}
        uppercase
        placeholder={placeholder}
      />
      {matchedEquip && (
        <div className="bg-[#0b1120] border border-emerald-700/50 rounded-lg px-2.5 py-1.5 text-[11px] font-mono text-emerald-300 grid grid-cols-1 sm:grid-cols-3 gap-1.5">
          <div>
            <span className="text-slate-400">EQ. NUMBER:</span>{' '}
            <strong className="text-white">{matchedEquip.unitNo || matchedEquip.code}</strong>
          </div>
          <div>
            <span className="text-slate-400">NEW EQ. NUMBER:</span>{' '}
            <strong className="text-yellow-300">{matchedEquip.newEqNo || '-'}</strong>
          </div>
          <div>
            <span className="text-slate-400">ORACLE NUMBER:</span>{' '}
            <strong className="text-sky-300">{matchedEquip.oracleNumber || matchedEquip.code || '-'}</strong>
          </div>
        </div>
      )}
    </div>
  );
};
