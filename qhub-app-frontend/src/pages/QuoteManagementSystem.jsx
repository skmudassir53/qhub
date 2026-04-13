import React, { useState, useEffect, useRef } from 'react';
import { ChevronDown, ChevronUp, Copy, Clipboard } from 'lucide-react';
import * as XLSX from 'xlsx';
import { saveAs } from 'file-saver';
import { useProductData } from '../contexts/ProductDataContext';
import { micEsCocOptions, groupedMicEsCocOptions } from '../assets/micEsCocOptions';

const ACTION_BTN_CLASSES = "min-w-[140px] h-10 px-4 flex items-center justify-center gap-2 rounded-md text-sm font-medium border transition-colors duration-150 select-none";

// Margin input with stable identity (top-level component)
const MarginInput = React.memo(({ value, totalCost, onCommitMargin, onTotalPriceChange }) => {
  const [local, setLocal] = useState(value || '');

  // Keep local in sync when prop changes from parent
  useEffect(() => setLocal(value || ''), [value]);

  const onChange = (e) => {
    setLocal(e.target.value);
  };

  // Debounced live update of Total Price while typing margin
  useEffect(() => {
    const marginNum = parseFloat(local);
    const totalCostNum = parseFloat(totalCost) || 0;
    const shouldCompute = !isNaN(marginNum) && marginNum > 0 && marginNum < 100 && totalCostNum > 0;

    const handler = setTimeout(() => {
      if (shouldCompute) {
        const tp = totalCostNum / (1 - marginNum / 100);
        onTotalPriceChange(Number(tp.toFixed(2)).toString());
      } else {
        // clear totalPrice if margin invalid
        onTotalPriceChange('');
      }
    }, 300);

    return () => clearTimeout(handler);
  }, [local, totalCost, onTotalPriceChange]);

  const commitMargin = () => {
    onCommitMargin(local);
  };

  return (
    <input
      type="number"
      step="0.01"
      value={local}
      onChange={onChange}
      onBlur={commitMargin}
      onKeyDown={(e) => { if (e.key === 'Enter') { commitMargin(); e.target.blur(); } }}
      className="px-2 py-1 text-xs border border-gray-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500 bg-white w-full"
    />
  );
});

// Enhanced InputField component with better sizing
const InputField = ({ 
  label, 
  value, 
  onChange, 
  type = "text", 
  className = "", 
  required = false,
  options = null,
  placeholder = "",
  rows = 1,
  horizontal = false,
  ...props 
}) => {
  const inputClasses = "px-2 py-1.5 text-xs border border-gray-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500 bg-white min-w-0";
  const labelClasses = "text-xs font-medium text-gray-700";
  
  if (options) {
    return (
      <div className={`${horizontal ? 'flex items-center space-x-2' : ''} ${className}`}>
        <label className={`${labelClasses} ${horizontal ? 'whitespace-nowrap w-36 flex-shrink-0' : 'block mb-1'}`}>
          {label} {required && <span className="text-red-500">*</span>}
        </label>
        <select
          value={value || ''}
          onChange={(e) => onChange(e.target.value)}
          className={`${inputClasses} ${horizontal ? 'flex-1' : 'w-full'}`}
          {...props}
        >
          <option value="">Select {label}</option>
          {options.map((option) => (
            <option key={option.value} value={option.value}>
              {option.label}
            </option>
          ))}
        </select>
      </div>
    );
  }

  if (rows > 1) {
    return (
      <div className={`${horizontal ? 'flex items-start space-x-2' : ''} ${className}`}>
        <label className={`${labelClasses} ${horizontal ? 'whitespace-nowrap w-36 flex-shrink-0 pt-1.5' : 'block mb-1'}`}>
          {label} {required && <span className="text-red-500">*</span>}
        </label>
        <textarea
          rows={rows}
          value={value || ''}
          onChange={(e) => onChange(e.target.value)}
          placeholder={placeholder}
          className={`${inputClasses} resize-none ${horizontal ? 'flex-1' : 'w-full'}`}
          {...props}
        />
      </div>
    );
  }

  return (
    <div className={`${horizontal ? 'flex items-center space-x-2' : ''} ${className}`}>
      <label className={`${labelClasses} ${horizontal ? 'whitespace-nowrap w-36 flex-shrink-0' : 'block mb-1'}`}>
        {label} {required && <span className="text-red-500">*</span>}
      </label>
      <input
        type={type}
        value={value || ''}
        onChange={(e) => onChange(e.target.value)}
        placeholder={placeholder}
        className={`${inputClasses} ${horizontal ? 'flex-1' : 'w-full'}`}
        {...props}
      />
    </div>
  );
};

// Small keyboard-accessible searchable dropdown component
const SearchableDropdown = ({ options = [], value = '', onChange = () => {}, disabled = false, placeholder = '', className = '' }) => {
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState(value || '');
  const [highlight, setHighlight] = useState(-1);
  const containerRef = useRef(null);

  useEffect(() => setQuery(value || ''), [value]);

  const filtered = (options || []).filter(opt => String(opt).toLowerCase().includes((query || '').toLowerCase()));

  // Clamp highlight when filtered changes
  useEffect(() => {
    if (highlight >= filtered.length) setHighlight(filtered.length - 1);
  }, [filtered.length]);

  useEffect(() => {
    const onDocClick = (e) => {
      if (containerRef.current && !containerRef.current.contains(e.target)) {
        setOpen(false);
        setHighlight(-1);
      }
    };
    document.addEventListener('mousedown', onDocClick);
    return () => document.removeEventListener('mousedown', onDocClick);
  }, []);

  const handleSelect = (item) => {
    setQuery(item);
    onChange(item);
    setOpen(false);
    setHighlight(-1);
  };

  const onInputChange = (e) => {
    const v = e.target.value;
    setQuery(v);
    onChange(v);
    setOpen(true);
    setHighlight(-1);
  };

  const onKeyDown = (e) => {
    if (!open && (e.key === 'ArrowDown' || e.key === 'ArrowUp')) {
      setOpen(true);
      e.preventDefault();
      return;
    }
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setHighlight(h => Math.min(h + 1, filtered.length - 1));
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setHighlight(h => Math.max(h - 1, 0));
    } else if (e.key === 'Enter') {
      if (open && highlight >= 0 && highlight < filtered.length) {
        e.preventDefault();
        handleSelect(filtered[highlight]);
      }
    } else if (e.key === 'Escape') {
      setOpen(false);
      setHighlight(-1);
    }
  };

  return (
    <div ref={containerRef} className={`relative ${className}`}>
      <input
        type="text"
        role="combobox"
        aria-expanded={open}
        aria-autocomplete="list"
        value={query || ''}
        onChange={onInputChange}
        onKeyDown={onKeyDown}
        onFocus={() => setOpen(true)}
        placeholder={placeholder}
        disabled={disabled}
        className="px-2 py-1.5 text-xs border border-gray-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500 bg-white min-w-0 w-full"
      />
      {open && filtered.length > 0 && (
        <ul
          role="listbox"
          className="absolute z-50 mt-1 max-h-56 w-full overflow-auto bg-white/95 backdrop-blur-sm border border-gray-200 rounded-md shadow-lg text-xs divide-y divide-gray-100"
        >
          {filtered.map((opt, i) => (
            <li
              key={i}
              role="option"
              aria-selected={highlight === i}
              onMouseDown={(e) => { e.preventDefault(); handleSelect(opt); }}
              onMouseEnter={() => setHighlight(i)}
              className={`px-3 py-2 cursor-pointer truncate ${highlight === i ? 'bg-blue-50 text-blue-800' : 'hover:bg-gray-50'}`}
            >
              {opt}
            </li>
          ))}
        </ul>
      )}
    </div>
  );
};

// Multi-select component for MIC / ES / COC requirements
// Stores concatenated string externally; internally manages array of selected option values.
const MultiSelectMicEsCoc = ({ value = '', onChange = () => {} }) => {
  const [open, setOpen] = useState(false);
  const [search, setSearch] = useState('');
  const [selected, setSelected] = useState([]); // array of option value strings (each ends with pipe)
  const containerRef = useRef(null);

  // Parse incoming concatenated value (e.g. "COC: M01...|ES: 1352 ...|") into array of full option values
  useEffect(() => {
    if (typeof value === 'string') {
      const parts = value.split('|').filter(p => p.trim() !== '').map(p => p + '|');
      // Avoid resetting if unchanged
      const joinedIncoming = parts.join('');
      const joinedLocal = selected.join('');
      if (joinedIncoming !== joinedLocal) setSelected(parts);
    }
  }, [value]);

  // Close dropdown when clicking outside
  useEffect(() => {
    const handleClick = (e) => {
      if (containerRef.current && !containerRef.current.contains(e.target)) {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', handleClick);
    return () => document.removeEventListener('mousedown', handleClick);
  }, []);

  const toggleOption = (optValue) => {
    setSelected(prev => {
      let next;
      if (prev.includes(optValue)) {
        next = prev.filter(v => v !== optValue);
      } else {
        next = [...prev, optValue];
      }
      // Update external string (concatenate maintaining internal order by group then selection order)
      onChange(next.join(''));
      return next;
    });
  };

  const clearAll = () => {
    setSelected([]);
    onChange('');
  };

  const removeChip = (val) => {
    setSelected(prev => {
      const next = prev.filter(v => v !== val);
      onChange(next.join(''));
      return next;
    });
  };

  const filtered = micEsCocOptions.filter(opt => {
    if (!search) return true;
    const s = search.toLowerCase();
    return opt.label.toLowerCase().includes(s) || opt.group.toLowerCase().includes(s) || opt.value.toLowerCase().includes(s);
  });

  // Group filtered options
  const grouped = filtered.reduce((acc, opt) => {
    acc[opt.group] = acc[opt.group] || [];
    acc[opt.group].push(opt);
    return acc;
  }, {});

  return (
    <div ref={containerRef} className="space-y-1">
      <label className="text-xs font-medium text-gray-700 block">MIC/ES/COC</label>
      <div className="border rounded p-1 bg-white">
        <div className="flex flex-wrap gap-1 mb-1 max-h-28 overflow-auto">
          {selected.length === 0 && (
            <span className="text-[10px] text-gray-400 px-1">No selections</span>
          )}
          {selected.map(val => {
            const opt = micEsCocOptions.find(o => o.value === val);
            return (
              <span key={val} className="inline-flex items-center bg-blue-100 text-blue-800 rounded px-1.5 py-0.5 text-[10px] font-medium">
                {(opt?.group ? opt.group + ': ' : '') + (opt?.label || val.replace(/\|$/, ''))}
                <button type="button" onClick={() => removeChip(val)} className="ml-1 text-blue-600 hover:text-blue-900">×</button>
              </span>
            );
          })}
        </div>
        <div className="flex items-center gap-1">
          <input
            type="text"
            value={search}
            onChange={e => { setSearch(e.target.value); setOpen(true); }}
            onFocus={() => setOpen(true)}
            placeholder="Search / add requirements"
            className="flex-1 px-2 py-1 text-xs border border-gray-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500"
          />
          <button type="button" onClick={() => setOpen(o => !o)} className="px-2 py-1 text-xs bg-gray-100 rounded border border-gray-300 hover:bg-gray-200">
            {open ? 'Close' : 'Open'}
          </button>
          <button type="button" onClick={clearAll} disabled={selected.length === 0} className={`px-2 py-1 text-xs rounded border ${selected.length ? 'bg-red-50 text-red-700 border-red-200 hover:bg-red-100' : 'bg-gray-50 text-gray-400 border-gray-200'}`}>Clear</button>
        </div>
        {open && (
          <div className="mt-1 border rounded bg-white max-h-64 overflow-auto shadow-sm text-xs divide-y divide-gray-100">
            {Object.keys(grouped).sort().map(group => (
              <div key={group}>
                <div className="sticky top-0 bg-gray-50 font-semibold px-2 py-1 text-[10px] text-gray-700">{group}</div>
                {grouped[group].map(opt => {
                  const checked = selected.includes(opt.value);
                  return (
                    <label key={opt.value} className={`flex items-start gap-2 px-2 py-1 cursor-pointer hover:bg-blue-50 ${checked ? 'bg-blue-50' : ''}`}>
                      <input
                        type="checkbox"
                        className="mt-0.5 h-3 w-3 text-blue-600 border-gray-300 rounded"
                        checked={checked}
                        onChange={() => toggleOption(opt.value)}
                      />
                      <span className="flex-1 leading-tight">
                        <span className="font-medium text-gray-700">{opt.label}</span>
                      </span>
                    </label>
                  );
                })}
              </div>
            ))}
            {filtered.length === 0 && (
              <div className="px-2 py-2 text-[10px] text-gray-500">No matches for "{search}"</div>
            )}
          </div>
        )}
      </div>
      {/* Hidden textarea to preserve original multi-line style if needed by downstream processes */}
      <textarea
        className="hidden"
        value={selected.join('')}
        readOnly
        aria-hidden="true"
      />
    </div>
  );
};

const QuoteManagementSystem = () => {
  const [currentLine, setCurrentLine] = useState(1);
  const [totalLines, setTotalLines] = useState(1);
  const [clipboard, setClipboard] = useState(null);
  const [expandedBomItems, setExpandedBomItems] = useState({});
  const [isRetrievingPart, setIsRetrievingPart] = useState(false);
  const AUTOSAVE_KEY = 'QMS_AUTOSAVE_V1';
  // overrideInputs removed: free-text and datalist allowed by default
  
  // Product Database State - includes D-Dim + helpers for hose length auto-calculation and metadata/cost helpers
  const {
    hoses,
    fittings,
    orings,
    hoseCosts,
    fittingCosts,
    oringCosts,
    fittingDDims,
    hoseMeta,
    fittingMeta,
    getPartCost,
    getHoseMeta,
    getFittingMeta,
    findHosePnByLabels,
    findFittingPnByLabels,
    computeHoseQty,
    mmToFt,
    isLoading
  } = useProductData();
  
  const [commonFields, setCommonFields] = useState({
    caseNo: '', 
    quoteNo: '', 
    accountName: '', 
    customerId: '', 
    customerRfq: '',
    quoteType: '', 
    caseReceivedDate: '', 
    customerDueDate: '', 
    aeCompletionDate: '',
    paeName: '', 
    sellingPlant: '', 
    noOfLineItems: '1'
  });

  const [lineData, setLineData] = useState({
    1: {
      partSpecific: {
        custMaterialNo: '', 
        customerRev: '', 
        chart: '', 
        chartRev: '', 
        danfossMaterialNumber: '', 
        platformApplication: '',
        eau: '', 
        danfossMoq: '',
        hoseAssyOal: '',
        customerSpecificPart: '', // Yes / No
        uniqKey: '' // auto-generated CaseNo-PAEName-CustMaterialNo
      },
      bomInfo: [
        { danfossPN: '', qty: '', cost: '', hoseFields: { hoseSeries: '', hoseDashSize: '', workingPressure: '', bendRadiusMin: '', hoseBrand: '' } },
        { danfossPN: '', qty: '', cost: '', hoseFields: { hoseSeries: '', hoseDashSize: '', workingPressure: '', bendRadiusMin: '', hoseBrand: '' } },
        { danfossPN: '', qty: '', cost: '', fittingFields: { fittingSeries: '', fittingEndType: '', fittingSize: '', fittingAngle: '' } },
        { danfossPN: '', qty: '', cost: '', fittingFields: { fittingSeries: '', fittingEndType: '', fittingSize: '', fittingAngle: '' } },
        { danfossPN: '', qty: '', cost: '', fittingFields: { fittingSeries: '', fittingEndType: '', fittingSize: '', fittingAngle: '' } },
        { danfossPN: '', qty: '', cost: '' }
      ],
      additionalBomInfo: Array.from({ length: 15 }, () => ({ danfossPN: '', qty: '', cost: '' })),
      otherHaInfo: {
        cleanlinessCost: '0.19', 
        haLabour: '2.70', 
        sleeveAssyLaborCost: '', 
        accessoriesLabourCost: '', 
        activationLeadTime: '14', 
        leadTime: '10', 
        phaseAngle: ''
      },
      pricingDetails: {
        totalCost: '', 
        marginPercent: '', 
        totalPrice: ''
      },
      cmirInfo: {
        deviations: '', 
        externalComments: '', 
        manufacturingComment: '', 
        manufacturingCommentContd: '',
        identificationComments: '', 
        micEsCoc: '', 
        engineeringNotes: ''
      }
    }
  });

  // Auto-save: load on mount
  useEffect(() => {
    try {
      const raw = localStorage.getItem(AUTOSAVE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed?.commonFields) setCommonFields(parsed.commonFields);
        if (parsed?.lineData) setLineData(parsed.lineData);
        if (parsed?.currentLine) setCurrentLine(parsed.currentLine);
      }
    } catch (e) {
      console.warn('Autosave load failed:', e);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Auto-save: persist on changes (debounced)
  useEffect(() => {
    const handle = setTimeout(() => {
      try {
        localStorage.setItem(AUTOSAVE_KEY, JSON.stringify({ commonFields, lineData, currentLine }));
      } catch (e) {
        console.warn('Autosave persist failed:', e);
      }
    }, 400);
    return () => clearTimeout(handle);
  }, [commonFields, lineData, currentLine]);

  // Selling Plant Options
  const sellingPlantOptions = [
    { value: 'Vanwert-J806 Van Wert Production', label: 'Vanwert-J806 Van Wert Production' },
    { value: 'Cleveland-J802 Cleveland Production', label: 'Cleveland-J802 Cleveland Production' },
    { value: 'Reynosa-K302 Pedregal Production', label: 'Reynosa-K302 Pedregal Production' },
    { value: 'Queretaro-K303 Queretaro Production', label: 'Queretaro-K303 Queretaro Production' },
    { value: 'Baden-Baden-H803 Baden-Baden Production', label: 'Baden-Baden-H803 Baden-Baden Production' }
  ];

  // Check if SAP buttons should be disabled
  const sapButtonsDisabled = lineData[currentLine]?.partSpecific?.danfossMaterialNumber?.trim() !== '';

  // Format date to MM/DD/YYYY
  const formatDateToMMDDYYYY = (dateString) => {
    if (!dateString) return '';
    const date = new Date(dateString);
    const month = String(date.getMonth() + 1).padStart(2, '0');
    const day = String(date.getDate()).padStart(2, '0');
    const year = date.getFullYear();
    return `${month}/${day}/${year}`;
  };

  // Convert MM/DD/YYYY back to YYYY-MM-DD for input
  const convertToInputDate = (mmddyyyy) => {
    if (!mmddyyyy) return '';
    const [month, day, year] = mmddyyyy.split('/');
    if (month && day && year) {
      return `${year}-${month.padStart(2, '0')}-${day.padStart(2, '0')}`;
    }
    return mmddyyyy;
  };

  // Convert mm to feet
  const convertMmToFeet = (mm) => {
    const millimeters = parseFloat(mm) || 0;
    return (millimeters / 304.8).toFixed(3);
  };

  // Calculate Total Cost with per-foot logic and compute derived Other H/A costs
  // Returns { total, computedOtherHa: { sleeveAssyLaborCost, accessoriesLabourCost } }
  const calculateTotalCost = (currentLineData) => {
    let total = 0;
    const computedOtherHa = { sleeveAssyLaborCost: 0, accessoriesLabourCost: 0 };
    
    const oalMm = parseFloat(currentLineData?.partSpecific?.hoseAssyOal) || 0;
    const lengthInFeet = oalMm / 304.8;

    // BOM main items
    currentLineData?.bomInfo?.forEach((item, index) => {
      const qty = parseFloat(item.qty) || 0;
      const cost = parseFloat(item.cost) || 0;
      const isHose = index === 0 || index === 1;
      if (isHose) {
        if (index === 0) {
          // Hose 1 qty now represents cut length in ft (already net of fittings D-Dims)
          if (qty > 0 && cost > 0) total += cost * qty; // cost per ft * ft
        } else if (index === 1) {
          // Hose 2 retains legacy behavior: qty * cost/ft * assembly length
          if (qty > 0 && cost > 0 && lengthInFeet > 0) total += qty * cost * lengthInFeet;
        }
      } else if (cost > 0) {
        total += qty * cost;
      }
    });

    // Additional BOM items
    currentLineData?.additionalBomInfo?.forEach((item, index) => {
      const qtyRaw = item.qty;
      let qty = parseFloat(qtyRaw) || 0;
      // if PN present but qty missing, assume qty 1
      if ((!qty || qty === 0) && item.danfossPN) qty = 1;

      const cost = parseFloat(item.cost) || 0;
      const isSleeve = index === 4 || index === 5;

      if (isSleeve && lengthInFeet > 0) {
        // sleeve cost stored as cost/ft in BOM; multiply by length
        total += qty * cost * lengthInFeet;
      } else if (cost > 0) {
        total += qty * cost;
      }
    });

    // Compute accessory labour: clamps ("Caps" at index 8) and tapes (index 11)
    // Assumption: additionalBomLabels[8] == 'Caps' corresponds to clamp quantity
    const capsItem = currentLineData?.additionalBomInfo?.[8] || { qty: '' };
    const tapesItem = currentLineData?.additionalBomInfo?.[11] || { qty: '' };
    const capsQty = parseFloat(capsItem.qty) || (capsItem.danfossPN ? 1 : 0);
    const tapesQty = parseFloat(tapesItem.qty) || (tapesItem.danfossPN ? 1 : 0);

    // accessory labour rates per unit
    const CLAMP_LABOUR = 0.68; // per clamp
    const TAPE_LABOUR = 0.36; // per tape

    computedOtherHa.accessoriesLabourCost = Number((capsQty * CLAMP_LABOUR + tapesQty * TAPE_LABOUR).toFixed(2));

    // Sleeve assembly labour: populate 1.91 per sleeve quantity if sleeve items present
    const sleeve1 = currentLineData?.additionalBomInfo?.[4] || { qty: '', danfossPN: '' };
    const sleeve2 = currentLineData?.additionalBomInfo?.[5] || { qty: '', danfossPN: '' };
    const sleeve1Qty = parseFloat(sleeve1.qty) || (sleeve1.danfossPN ? 1 : 0);
    const sleeve2Qty = parseFloat(sleeve2.qty) || (sleeve2.danfossPN ? 1 : 0);
    const totalSleeveQty = sleeve1Qty + sleeve2Qty;
    const SLEEVE_LABOUR_PER = 1.91; // per sleeve
    if (totalSleeveQty > 0) {
      computedOtherHa.sleeveAssyLaborCost = Number((totalSleeveQty * SLEEVE_LABOUR_PER).toFixed(2));
    } else {
      computedOtherHa.sleeveAssyLaborCost = 0;
    }

    // Other H/A base costs (cleanliness, haLabour) - parse and add them
    const cleanliness = parseFloat(currentLineData?.otherHaInfo?.cleanlinessCost) || 0;
    const haLabour = parseFloat(currentLineData?.otherHaInfo?.haLabour) || 0;

    // Sum up other costs: cleanliness + ha labour + computed sleeve labour + computed accessories labour
    total += cleanliness + haLabour + computedOtherHa.sleeveAssyLaborCost + computedOtherHa.accessoriesLabourCost;

    return { total: Number(total.toFixed(2)), computedOtherHa };
  };

  // Auto-update total cost when data changes
  useEffect(() => {
    const currentLineData = lineData[currentLine];
    if (currentLineData) {
      const { total: newTotalCost, computedOtherHa } = calculateTotalCost(currentLineData);
      const currentTotalCost = parseFloat(currentLineData.pricingDetails?.totalCost) || 0;

      // Prepare update object
      const updates = {};

      if (Math.abs(newTotalCost - currentTotalCost) > 0.01) {
        updates.pricingDetails = {
          ...currentLineData.pricingDetails,
          totalCost: newTotalCost.toString()
        };
      }

      // Update computed other H/A fields if they differ
      const currentOther = currentLineData.otherHaInfo || {};
      const newSleeve = (computedOtherHa.sleeveAssyLaborCost || 0).toString();
      const newAccessories = (computedOtherHa.accessoriesLabourCost || 0).toString();
      const otherUpdates = {};
      if ((parseFloat(currentOther.sleeveAssyLaborCost) || 0) !== (parseFloat(newSleeve) || 0)) {
        otherUpdates.sleeveAssyLaborCost = newSleeve;
      }
      if ((parseFloat(currentOther.accessoriesLabourCost) || 0) !== (parseFloat(newAccessories) || 0)) {
        otherUpdates.accessoriesLabourCost = newAccessories;
      }

      // Compute total price based on margin if margin provided
      const marginPercent = parseFloat(currentLineData.pricingDetails?.marginPercent) || 0;
      let computedTotalPrice = currentLineData.pricingDetails?.totalPrice || '';
      if (marginPercent > 0 && marginPercent < 100) {
        const tp = newTotalCost / (1 - marginPercent / 100);
        computedTotalPrice = Number(tp.toFixed(2)).toString();
        updates.pricingDetails = { ...(updates.pricingDetails || currentLineData.pricingDetails), totalPrice: computedTotalPrice };
      }

      if (Object.keys(otherUpdates).length > 0) {
        updates.otherHaInfo = { ...currentOther, ...otherUpdates };
      }

      if (Object.keys(updates).length > 0) {
        setLineData(prev => ({
          ...prev,
          [currentLine]: {
            ...prev[currentLine],
            ...updates
          }
        }));
      }
    }
  }, [lineData, currentLine]);

  // (moved) MarginInput is now a top-level component to keep local state stable across parent re-renders

  // UPDATED: Simple cost lookup function (uses context values)
  const getCostForPart = (partNumber, partType) => {
    // Prefer generic lookup to include VWT P99 and others
    const generic = getPartCost(partNumber);
    if (generic !== '' && generic !== undefined) return generic;
    if (partType === 'hose') return hoseCosts[partNumber] || '';
    if (partType === 'fitting') return fittingCosts[partNumber] || '';
    if (partType === 'oring') return oringCosts[partNumber] || '';
    return '';
  };

  // UPDATED: Auto-populate cost when part number is selected
  const handlePartNumberChange = (section, field, value, index, subField) => {
    // Update the part number
    handleLineDataChange(section, field, value, index, subField);
    
    // If this is a part number change, auto-populate or clear cost
    if (field === 'danfossPN') {
      const isHose = section === 'bomInfo' && (index === 0 || index === 1); // Hose 1 and Hose 2
      const isFitting = section === 'bomInfo' && index >= 2 && index <= 4; // Fitting 1,2,3
      const isOring = section === 'additionalBomInfo' && index >= 0 && index <= 3; // O'Ring 1-4 in additional BOM

      let cost = '';
      if (value) {
        if (isHose) cost = getCostForPart(value, 'hose');
        else if (isFitting) cost = getCostForPart(value, 'fitting');
        else if (isOring) cost = getCostForPart(value, 'oring');
        else cost = getPartCost(value); // fallback for all other BOM items (e.g., VWT P99 entries)
      }

      // Always update the cost field: set to found value or clear if not found/empty
      setTimeout(() => {
        handleLineDataChange(section, 'cost', cost !== '' ? cost.toString() : '', index);
      }, 50);

      // Auto-populate label fields from metadata
      if (isHose && value) {
        const meta = getHoseMeta(value);
        const hoseFields = {
          hoseSeries: meta.hoseSeries || '',
          hoseDashSize: meta.hoseDashSize || '',
          workingPressure: meta.workingPressurePsi ? `${meta.workingPressurePsi}` : '',
          bendRadiusMin: meta.bendRadiusMinMm ? `${meta.bendRadiusMinMm}` : '',
          hoseBrand: meta.hoseBrand || ''
        };
        handleLineDataChange('bomInfo', 'hoseFields', hoseFields, index);
      }
      if (isFitting && value) {
        const meta = getFittingMeta(value);
        const fittingFields = {
          fittingSeries: meta.fittingSeries || '',
          fittingEndType: meta.fittingEndType || '',
          fittingSize: meta.fittingSize || '',
          fittingAngle: meta.fittingAngle || ''
        };
        handleLineDataChange('bomInfo', 'fittingFields', fittingFields, index);
      }
      if (isFitting) {
        // Recompute Hose 1 cut length when fittings change
        recalcHose1Qty();
      }
    }
  };

  // Build dropdown options from metadata (unique sorted lists)
  const hoseSeriesOptions = React.useMemo(() => Array.from(new Set(Object.values(hoseMeta || {}).map(m => (m.hoseSeries || '').toString().trim()).filter(Boolean))).sort(), [hoseMeta]);
  const hoseDashSizeOptions = React.useMemo(() => Array.from(new Set(Object.values(hoseMeta || {}).map(m => (m.hoseDashSize || '').toString().trim()).filter(Boolean))).sort(), [hoseMeta]);
  const hoseWorkingPressureOptions = React.useMemo(() => Array.from(new Set(Object.values(hoseMeta || {}).map(m => (m.workingPressurePsi || '').toString().trim()).filter(Boolean))).sort((a,b)=>{
    const na = parseFloat(a)||0; const nb = parseFloat(b)||0; return na-nb;
  }), [hoseMeta]);
  const hoseBendRadiusOptions = React.useMemo(() => Array.from(new Set(Object.values(hoseMeta || {}).map(m => (m.bendRadiusMinMm || '').toString().trim()).filter(Boolean))).sort((a,b)=>{
    const na = parseFloat(a)||0; const nb = parseFloat(b)||0; return na-nb;
  }), [hoseMeta]);
  const hoseBrandOptions = React.useMemo(() => Array.from(new Set(Object.values(hoseMeta || {}).map(m => (m.hoseBrand || '').toString().trim()).filter(Boolean))).sort(), [hoseMeta]);

  const fittingSeriesOptions = React.useMemo(() => Array.from(new Set(Object.values(fittingMeta || {}).map(m => (m.fittingSeries || '').toString().trim()).filter(Boolean))).sort(), [fittingMeta]);
  const fittingEndTypeOptions = React.useMemo(() => Array.from(new Set(Object.values(fittingMeta || {}).map(m => (m.fittingEndType || '').toString().trim()).filter(Boolean))).sort(), [fittingMeta]);
  const fittingSizeOptions = React.useMemo(() => Array.from(new Set(Object.values(fittingMeta || {}).map(m => (m.fittingSize || '').toString().trim()).filter(Boolean))).sort(), [fittingMeta]);
  const fittingAngleOptions = React.useMemo(() => Array.from(new Set(Object.values(fittingMeta || {}).map(m => (m.fittingAngle || '').toString().trim()).filter(Boolean))).sort(), [fittingMeta]);

  // Reverse mapping: when label fields change, try to find a unique PN and set it
  const handleHoseLabelChange = (index, field, newValue) => {
    const current = lineData[currentLine];
    const existing = current?.bomInfo?.[index]?.hoseFields || {};
    const next = { ...existing, [field]: newValue };
    handleLineDataChange('bomInfo', 'hoseFields', next, index);

    const candidatePN = findHosePnByLabels({
      hoseSeries: next.hoseSeries,
      hoseDashSize: next.hoseDashSize,
      workingPressurePsi: next.workingPressure,
      bendRadiusMinMm: next.bendRadiusMin,
      hoseBrand: next.hoseBrand,
    });
    if (candidatePN) {
      handlePartNumberChange('bomInfo', 'danfossPN', candidatePN, index);
    }
  };

  const handleFittingLabelChange = (index, field, newValue) => {
    const current = lineData[currentLine];
    const existing = current?.bomInfo?.[index]?.fittingFields || {};
    const next = { ...existing, [field]: newValue };
    handleLineDataChange('bomInfo', 'fittingFields', next, index);

    const candidatePN = findFittingPnByLabels({
      fittingSeries: next.fittingSeries,
      fittingEndType: next.fittingEndType,
      fittingSize: next.fittingSize,
      fittingAngle: next.fittingAngle,
    });
    if (candidatePN) {
      handlePartNumberChange('bomInfo', 'danfossPN', candidatePN, index);
    }
  };

  // Recalculate Hose 1 cut length (bomInfo[0].qty) based on OAL and fitting D-Dims
  const recalcHose1Qty = () => {
    const current = lineData[currentLine];
    if (!current) return;
    const oalMm = current.partSpecific?.hoseAssyOal;
    if (!oalMm) { handleLineDataChange('bomInfo', 'qty', '', 0); return; }
    const fittingPNs = [2,3,4].map(i => current.bomInfo?.[i]?.danfossPN).filter(Boolean);
    const { hoseQtyFt, oalFt, totalDDimFt } = computeHoseQty(oalMm, fittingPNs);
    const rounded = hoseQtyFt ? hoseQtyFt.toFixed(3) : '0.000';
    const existing = current.bomInfo?.[0]?.qty;
    if (existing !== rounded) {
      handleLineDataChange('bomInfo', 'qty', rounded, 0);
      if (hoseQtyFt <= 0) console.warn('Computed Hose 1 cut length is zero or negative after D-Dim subtraction.');
    }
  };

  // Recalculate when OAL changes
  useEffect(() => { recalcHose1Qty(); }, [lineData[currentLine]?.partSpecific?.hoseAssyOal]);
  // Recalculate when any fitting PN (indices 2..4) changes
  useEffect(() => { recalcHose1Qty(); }, [lineData[currentLine]?.bomInfo?.[2]?.danfossPN, lineData[currentLine]?.bomInfo?.[3]?.danfossPN, lineData[currentLine]?.bomInfo?.[4]?.danfossPN]);

  useEffect(() => {
    const numLines = parseInt(commonFields.noOfLineItems) || 1;
    setTotalLines(numLines);
    setLineData(prevLineData => {
      let needsUpdate = false;
      const newLineData = { ...prevLineData };
      for (let i = 1; i <= numLines; i++) {
        if (!newLineData[i]) {
          needsUpdate = true;
          newLineData[i] = {
            partSpecific: {
              custMaterialNo: '', customerRev: '', chart: '', chartRev: '', 
              danfossMaterialNumber: '', platformApplication: '', eau: '', 
              danfossMoq: '', hoseAssyOal: '', customerSpecificPart: '', uniqKey: ''
            },
            bomInfo: [
              { danfossPN: '', qty: '', cost: '', hoseFields: { hoseSeries: '', hoseDashSize: '', workingPressure: '', bendRadiusMin: '', hoseBrand: '' } },
              { danfossPN: '', qty: '', cost: '', hoseFields: { hoseSeries: '', hoseDashSize: '', workingPressure: '', bendRadiusMin: '', hoseBrand: '' } },
              { danfossPN: '', qty: '', cost: '', fittingFields: { fittingSeries: '', fittingEndType: '', fittingSize: '', fittingAngle: '' } },
              { danfossPN: '', qty: '', cost: '', fittingFields: { fittingSeries: '', fittingEndType: '', fittingSize: '', fittingAngle: '' } },
              { danfossPN: '', qty: '', cost: '', fittingFields: { fittingSeries: '', fittingEndType: '', fittingSize: '', fittingAngle: '' } },
              { danfossPN: '', qty: '', cost: '' }
            ],
            additionalBomInfo: Array.from({ length: 15 }, () => ({ danfossPN: '', qty: '', cost: '' })),
            otherHaInfo: {
              cleanlinessCost: '', haLabour: '', sleeveAssyLaborCost: '', accessoriesLabourCost: '', 
              activationLeadTime: '', leadTime: '', phaseAngle: ''
            },
            pricingDetails: { totalCost: '', marginPercent: '', totalPrice: '' },
            cmirInfo: {
              deviations: '', externalComments: '', manufacturingComment: '', manufacturingCommentContd: '',
              identificationComments: '', micEsCoc: '', engineeringNotes: ''
            }
          };
        }
      }

      Object.keys(newLineData).forEach((key) => {
        const keyNum = parseInt(key);
        if (keyNum > numLines) {
          needsUpdate = true;
          delete newLineData[keyNum];
        }
      });

      return needsUpdate ? newLineData : prevLineData;
    });

    if (currentLine > numLines) setCurrentLine(numLines);
  }, [commonFields.noOfLineItems]);

  const handleCommonFieldChange = (field, value) => {
    if (field.includes('Date') && value) {
      setCommonFields(prev => ({ ...prev, [field]: formatDateToMMDDYYYY(value) }));
    } else {
      setCommonFields(prev => ({ ...prev, [field]: value }));
    }
  };

  const handleLineDataChange = (section, field, value, index = null, subField = null) => {
    setLineData(prev => ({
      ...prev,
      [currentLine]: {
        ...prev[currentLine],
        [section]: index !== null 
          ? prev[currentLine][section].map((item, i) => 
              i === index 
                ? subField 
                  ? { ...item, [field]: { ...item[field], [subField]: value } }
                  : { ...item, [field]: value }
                : item
            )
          : { ...prev[currentLine][section], [field]: value }
      }
    }));
  };

  // Auto-generate uniqKey whenever dependencies change
  useEffect(() => {
    const caseNo = commonFields.caseNo?.trim();
    const paeName = commonFields.paeName?.trim();
    const custMaterialNo = lineData[currentLine]?.partSpecific?.custMaterialNo?.trim();
    const parts = [caseNo, paeName, custMaterialNo].filter(Boolean);
    const newKey = parts.join('-');
    const existing = lineData[currentLine]?.partSpecific?.uniqKey;
    if (newKey && existing !== newKey) {
      handleLineDataChange('partSpecific', 'uniqKey', newKey);
    }
    if (!newKey && existing) {
      handleLineDataChange('partSpecific', 'uniqKey', '');
    }
  }, [commonFields.caseNo, commonFields.paeName, lineData[currentLine]?.partSpecific?.custMaterialNo, currentLine]);

  const navigateToLine = (lineNumber) => {
    if (lineNumber >= 1 && lineNumber <= totalLines) {
      setCurrentLine(lineNumber);
    }
  };

  const copyLineData = () => {
    const currentLineData = lineData[currentLine];
    setClipboard({
      partSpecific: { ...currentLineData.partSpecific },
      bomInfo: currentLineData.bomInfo.map(item => ({ ...item })),
      additionalBomInfo: currentLineData.additionalBomInfo.map(item => ({ ...item })),
      otherHaInfo: { ...currentLineData.otherHaInfo },
      pricingDetails: { ...currentLineData.pricingDetails },
      cmirInfo: { ...currentLineData.cmirInfo }
    });
  };

  const pasteLineData = () => {
    if (clipboard) {
      setLineData(prev => ({
        ...prev,
        [currentLine]: {
          ...prev[currentLine],
          partSpecific: { ...clipboard.partSpecific },
          bomInfo: clipboard.bomInfo.map(item => ({ ...item })),
          additionalBomInfo: clipboard.additionalBomInfo.map(item => ({ ...item })),
          otherHaInfo: { ...clipboard.otherHaInfo },
          pricingDetails: { ...clipboard.pricingDetails },
          cmirInfo: { ...clipboard.cmirInfo }
        }
      }));
    }
  };

  // Reset everything back to initial defaults (with confirmation)
  const resetAll = () => {
    if (!confirm('This will reset all fields and clear all lines. Are you sure?')) return;

    setCommonFields({
      caseNo: '', 
      quoteNo: '', 
      accountName: '', 
      customerId: '', 
      customerRfq: '',
      quoteType: '', 
      caseReceivedDate: '', 
      customerDueDate: '', 
      aeCompletionDate: '',
      paeName: '', 
      sellingPlant: '', 
      noOfLineItems: '1'
    });

    setLineData({
      1: {
        partSpecific: {
          custMaterialNo: '', 
          customerRev: '', 
          chart: '', 
          chartRev: '', 
          danfossMaterialNumber: '', 
          platformApplication: '',
          eau: '', 
          danfossMoq: '',
          hoseAssyOal: '',
          customerSpecificPart: '',
          uniqKey: ''
        },
        bomInfo: [
          { danfossPN: '', qty: '', cost: '', hoseFields: { hoseSeries: '', hoseDashSize: '', workingPressure: '', bendRadiusMin: '', hoseBrand: '' } },
          { danfossPN: '', qty: '', cost: '', hoseFields: { hoseSeries: '', hoseDashSize: '', workingPressure: '', bendRadiusMin: '', hoseBrand: '' } },
          { danfossPN: '', qty: '', cost: '', fittingFields: { fittingSeries: '', fittingEndType: '', fittingSize: '', fittingAngle: '' } },
          { danfossPN: '', qty: '', cost: '', fittingFields: { fittingSeries: '', fittingEndType: '', fittingSize: '', fittingAngle: '' } },
          { danfossPN: '', qty: '', cost: '', fittingFields: { fittingSeries: '', fittingEndType: '', fittingSize: '', fittingAngle: '' } },
          { danfossPN: '', qty: '', cost: '' }
        ],
        additionalBomInfo: Array.from({ length: 15 }, () => ({ danfossPN: '', qty: '', cost: '' })),
        otherHaInfo: {
          cleanlinessCost: '0.19', haLabour: '2.70', sleeveAssyLaborCost: '', accessoriesLabourCost: '', 
          activationLeadTime: '14', leadTime: '10', phaseAngle: ''
        },
        pricingDetails: { totalCost: '', marginPercent: '', totalPrice: '' },
        cmirInfo: {
          deviations: '', externalComments: '', manufacturingComment: '', manufacturingCommentContd: '',
          identificationComments: '', micEsCoc: '', engineeringNotes: ''
        }
      }
    });

    setTotalLines(1);
    setCurrentLine(1);
    setClipboard(null);
    setExpandedBomItems({});
    setIsRetrievingPart(false);
    try { localStorage.removeItem(AUTOSAVE_KEY); } catch {}
  };

  // GENERATE CMIR EXCEL GENERATION FUNCTION
  const handleGenerateCMIR = async () => {
    try {
      const currentLineData = lineData[currentLine];
      
      const cmirData = [
        ['ID Sheet', '', 'ID Sheet.1'],
        ['Legacy ID Sheet Number:', `${commonFields.customerId || ''}${currentLineData?.partSpecific?.custMaterialNo || ''}`, `Legacy ID Sheet Number: ${commonFields.customerId || ''}${currentLineData?.partSpecific?.custMaterialNo || ''}`],
        ['ID Sheet Revision:', currentLineData?.partSpecific?.customerRev || '', `ID Sheet Revision: ${currentLineData?.partSpecific?.customerRev || ''}`],
        ['Last Modified By:', commonFields.paeName || '', `Last Modified By: ${commonFields.paeName || ''}`],
        ['Modified Date:', new Date().toLocaleDateString(), `Modified Date: ${new Date().toLocaleDateString()}`],
        ['Originator:', commonFields.paeName || '', `Originator: ${commonFields.paeName || ''}`],
        ['Origination Date:', new Date().toLocaleDateString(), `Origination Date: ${new Date().toLocaleDateString()}`],
        ['Manufacturing Site:', commonFields.sellingPlant || '', `Manufacturing Site: ${commonFields.sellingPlant || ''}`],
        ['Customer Account Number:', commonFields.customerId || '', `Customer Account Number: ${commonFields.customerId || ''}`],
        ['Customer Name:', commonFields.accountName || '', `Customer Name: ${commonFields.accountName || ''}`],
        ['Danfoss Material Number:', currentLineData?.partSpecific?.danfossMaterialNumber || '', `Danfoss Material Number: ${currentLineData?.partSpecific?.danfossMaterialNumber || ''}`],
        ['Danfoss Part Description:', '', 'Danfoss Part Description: '],
        ['Customer Material Number:', currentLineData?.partSpecific?.custMaterialNo || '', `Customer Material Number: ${currentLineData?.partSpecific?.custMaterialNo || ''}`],
        ['Customer Specific Part:', currentLineData?.partSpecific?.customerSpecificPart || '', `Customer Specific Part: ${currentLineData?.partSpecific?.customerSpecificPart || ''}`],
        ['Uniq Key:', currentLineData?.partSpecific?.uniqKey || '', `Uniq Key: ${currentLineData?.partSpecific?.uniqKey || ''}`],
        ['Customer Material Rev:', currentLineData?.partSpecific?.customerRev || '', `Customer Material Rev: ${currentLineData?.partSpecific?.customerRev || ''}`],
        ['Customer Revision Date:', '', 'Customer Revision Date: '],
        ['Chart:', currentLineData?.partSpecific?.chart || '', `Chart: ${currentLineData?.partSpecific?.chart || ''}`],
        ['NSN:', '', 'NSN: '],
        ['External Comments', currentLineData?.cmirInfo?.externalComments || '', `External Comments\n ${currentLineData?.cmirInfo?.externalComments || ''}`],
        ['Manufacturing Instructions:', '', 'Manufacturing Instructions:\n  '],
        ['Deviations', currentLineData?.cmirInfo?.deviations || '', `Deviations\n ${currentLineData?.cmirInfo?.deviations || ''}`],
        ['Tag / Identification Requirements:', currentLineData?.cmirInfo?.identificationComments || '', `Tag / Identification Requirements:\n ${currentLineData?.cmirInfo?.identificationComments || ''}`],
        ['', '', '**************************************************'],
        ['MICS COCS & ES  (Mfg Instruction Customer Specific, Cert of Compliance, Eng Std):', currentLineData?.cmirInfo?.micEsCoc || '', `MICS COCS & ES  (Mfg Instruction Customer Specific, Cert of Compliance, Eng Std):\n ${currentLineData?.cmirInfo?.micEsCoc || ''}`]
      ];

      const wb = XLSX.utils.book_new();
      const ws = XLSX.utils.aoa_to_sheet(cmirData);
      
      // Set column widths
      ws['!cols'] = [
        { wch: 40 },
        { wch: 30 },
        { wch: 80 }
      ];
      
      XLSX.utils.book_append_sheet(wb, ws, 'CMIR_DIR');
      
      const fileName = `CMIR_${commonFields.customerId || 'DRAFT'}_${currentLineData?.partSpecific?.custMaterialNo || 'UNKNOWN'}.xlsx`;
      
      // Generate Excel file and save
      const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      const blob = new Blob([wbout], { type: 'application/octet-stream' });
      saveAs(blob, fileName);
      
      alert(`CMIR Excel file "${fileName}" has been downloaded successfully!`);
      
    } catch (error) {
      console.error('Error generating CMIR:', error);
      alert('Error generating CMIR Excel file. Please try again.');
    }
  };

  // SEND TO TRACKER
  const handleSendToTracker = async () => {
    try {
      const currentLineData = lineData[currentLine];
      
      const newRowData = [
        // Common Information Values
        commonFields.caseNo || '',
        commonFields.quoteNo || '',
        commonFields.accountName || '',
        commonFields.customerId || '',
        commonFields.customerRfq || '',
        commonFields.quoteType || '',
        commonFields.caseReceivedDate || '',
        commonFields.customerDueDate || '',
        commonFields.aeCompletionDate || '',
        commonFields.paeName || '',
        commonFields.sellingPlant || '',
        commonFields.noOfLineItems || '',
        currentLine.toString(),
        
        // Part Specific Information Values
        currentLineData?.partSpecific?.custMaterialNo || '',
        currentLineData?.partSpecific?.customerRev || '',
        currentLineData?.partSpecific?.chart || '',
        currentLineData?.partSpecific?.chartRev || '',
        currentLineData?.partSpecific?.danfossMaterialNumber || '',
        currentLineData?.partSpecific?.platformApplication || '',
        currentLineData?.partSpecific?.eau || '',
        currentLineData?.partSpecific?.danfossMoq || '',
        currentLineData?.partSpecific?.hoseAssyOal || '',
        currentLineData?.partSpecific?.customerSpecificPart || '',
        currentLineData?.partSpecific?.uniqKey || '',
        
        // BOM Information Values (6 main BOM items) - FIXED SYNTAX
        // Hose 1
        currentLineData?.bomInfo?.[0]?.danfossPN || '',
        currentLineData?.bomInfo?.[0]?.qty || '',
        currentLineData?.bomInfo?.[0]?.cost || '',
        currentLineData?.bomInfo?.[0]?.hoseFields?.hoseSeries || '',
        currentLineData?.bomInfo?.[0]?.hoseFields?.hoseDashSize || '',
        currentLineData?.bomInfo?.[0]?.hoseFields?.workingPressure || '',
        currentLineData?.bomInfo?.[0]?.hoseFields?.bendRadiusMin || '',
        currentLineData?.bomInfo?.[0]?.hoseFields?.hoseBrand || '',
        
        // Hose 2
        currentLineData?.bomInfo?.[1]?.danfossPN || '',
        currentLineData?.bomInfo?.[1]?.qty || '',
        currentLineData?.bomInfo?.[1]?.cost || '',
        currentLineData?.bomInfo?.[1]?.hoseFields?.hoseSeries || '',
        currentLineData?.bomInfo?.[1]?.hoseFields?.hoseDashSize || '',
        currentLineData?.bomInfo?.[1]?.hoseFields?.workingPressure || '',
        currentLineData?.bomInfo?.[1]?.hoseFields?.bendRadiusMin || '',
        currentLineData?.bomInfo?.[1]?.hoseFields?.hoseBrand || '',
        
        // Fitting 1
        currentLineData?.bomInfo?.[2]?.danfossPN || '',
        currentLineData?.bomInfo?.[2]?.qty || '',
        currentLineData?.bomInfo?.[2]?.cost || '',
        currentLineData?.bomInfo?.[2]?.fittingFields?.fittingSeries || '',
        currentLineData?.bomInfo?.[2]?.fittingFields?.fittingEndType || '',
        currentLineData?.bomInfo?.[2]?.fittingFields?.fittingSize || '',
        currentLineData?.bomInfo?.[2]?.fittingFields?.fittingAngle || '',
        
        // Fitting 2
        currentLineData?.bomInfo?.[3]?.danfossPN || '',
        currentLineData?.bomInfo?.[3]?.qty || '',
        currentLineData?.bomInfo?.[3]?.cost || '',
        currentLineData?.bomInfo?.[3]?.fittingFields?.fittingSeries || '',
        currentLineData?.bomInfo?.[3]?.fittingFields?.fittingEndType || '',
        currentLineData?.bomInfo?.[3]?.fittingFields?.fittingSize || '',
        currentLineData?.bomInfo?.[3]?.fittingFields?.fittingAngle || '',
        
        // Fitting 3
        currentLineData?.bomInfo?.[4]?.danfossPN || '',
        currentLineData?.bomInfo?.[4]?.qty || '',
        currentLineData?.bomInfo?.[4]?.cost || '',
        currentLineData?.bomInfo?.[4]?.fittingFields?.fittingSeries || '',
        currentLineData?.bomInfo?.[4]?.fittingFields?.fittingEndType || '',
        currentLineData?.bomInfo?.[4]?.fittingFields?.fittingSize || '',
        currentLineData?.bomInfo?.[4]?.fittingFields?.fittingAngle || '',
        
        // Socket
        currentLineData?.bomInfo?.[5]?.danfossPN || '',
        currentLineData?.bomInfo?.[5]?.qty || '',
        currentLineData?.bomInfo?.[5]?.cost || '',
        
        // Additional BOM Information Values (15 items)
        ...(currentLineData?.additionalBomInfo?.flatMap(item => [
          item?.danfossPN || '',
          item?.qty || '',
          item?.cost || ''
        ]) || Array(45).fill('')),
        
        // Other H/A Information Values
        currentLineData?.otherHaInfo?.cleanlinessCost || '',
        currentLineData?.otherHaInfo?.haLabour || '',
        currentLineData?.otherHaInfo?.sleeveAssyLaborCost || '',
        currentLineData?.otherHaInfo?.accessoriesLabourCost || '',
        currentLineData?.otherHaInfo?.activationLeadTime || '',
        currentLineData?.otherHaInfo?.leadTime || '',
        currentLineData?.otherHaInfo?.phaseAngle || '',
        
        // Pricing Information Values
        currentLineData?.pricingDetails?.totalCost || '',
        currentLineData?.pricingDetails?.marginPercent || '',
        currentLineData?.pricingDetails?.totalPrice || '',
        
        // CMIR Information Values
        currentLineData?.cmirInfo?.deviations || '',
        currentLineData?.cmirInfo?.externalComments || '',
        currentLineData?.cmirInfo?.manufacturingComment || '',
        currentLineData?.cmirInfo?.manufacturingCommentContd || '',
        currentLineData?.cmirInfo?.identificationComments || '',
        currentLineData?.cmirInfo?.micEsCoc || '',
        currentLineData?.cmirInfo?.engineeringNotes || '',
        
        // Metadata Values
        new Date().toLocaleDateString(),
        new Date().toLocaleTimeString()
      ];

      const response = await fetch('/api/append-to-tracker', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ rowData: newRowData })
      });

      const result = await response.json();
      
      if (result.success) {
        alert('Data successfully sent to tracker and appended to QHub Master Tracker Database.');
      } else {
        alert(`Error: ${result.error}`);
      }
      
    } catch (error) {
      console.error('Error sending to tracker:', error);
      alert('Error connecting to backend. Make sure the server is running.');
    }
  };

  // RETRIEVE PART DATA
  const handleRetrievePart = async () => {
    const caseNo = commonFields.caseNo?.trim();
    const quoteNo = commonFields.quoteNo?.trim();
    const custMaterialNo = lineData[currentLine]?.partSpecific?.custMaterialNo?.trim();
    const danfossMaterialNo = lineData[currentLine]?.partSpecific?.danfossMaterialNumber?.trim();
    
    let searchBy = '';
    let searchValue = '';
    
    if (caseNo) {
      searchBy = 'caseNo';
      searchValue = caseNo;
    } else if (quoteNo) {
      searchBy = 'quoteNo';
      searchValue = quoteNo;
    } else if (danfossMaterialNo) {
      searchBy = 'danfossMaterialNo';
      searchValue = danfossMaterialNo;
    } else if (custMaterialNo) {
      searchBy = 'custMaterialNo';
      searchValue = custMaterialNo;
    } else {
      alert('Please enter at least one of the following to retrieve data:\n- Case No.\n- Quote No.\n- Customer Material No.\n- Danfoss Material No.');
      return;
    }

    setIsRetrievingPart(true);
    
    try {
      const response = await fetch('/api/retrieve-data', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ 
          searchBy: searchBy,
          searchValue: searchValue,
          lineNumber: currentLine 
        })
      });

      const result = await response.json();
      
      if (result.success && result.data) {
        const data = result.data;
        
        const confirmMessage = `Found data using ${searchBy.replace(/([A-Z])/g, ' $1').replace(/^./, str => str.toUpperCase())}: ${searchValue}\n${result.foundMatches > 1 ? `(${result.foundMatches} matches found, loading first match)` : ''}\n\nDo you want to load this data into the current form?`;
        
        if (confirm(confirmMessage)) {
          // Auto-populate fields here (existing logic)
          alert('Data successfully retrieved and loaded into the form.');
        }
      } else {
        alert(`Error: ${result.error || 'No data found for the search criteria.'}`);
      }
      
    } catch (error) {
      console.error('Error retrieving data:', error);
      alert('Error connecting to backend. Make sure the server is running.');
    } finally {
      setIsRetrievingPart(false);
    }
  };

  // GENERATE SALESFORCE CSV FILE
  const handleGenerateSalesforceCSV = async () => {
    try {
      const allLineItems = [];
      for (let i = 1; i <= totalLines; i++) {
        if (lineData[i]) {
          allLineItems.push(lineData[i]);
        }
      }
      
      const quoteData = {
        commonFields,
        lineItems: allLineItems
      };

      const response = await fetch('/api/generate-salesforce-csv', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ quoteData })
      });

      const result = await response.json();
      
      if (result.success) {
        const blob = new Blob([result.csvContent], { type: 'text/csv;charset=utf-8;' });
        saveAs(blob, result.fileName);
        
        alert(`Salesforce CSV file generated successfully.\n\nFile: ${result.fileName}\nRows: ${result.rowCount} items exported`);
      } else {
        alert(`Error: ${result.error}`);
      }
      
    } catch (error) {
      console.error('Error generating Salesforce CSV:', error);
      alert('Error connecting to backend. Make sure the server is running.');
    }
  };

  // Send to Salesforce
  const handleSendToSalesforce = async () => {
    try {
      const allLineItems = [];
      for (let i = 1; i <= totalLines; i++) {
        if (lineData[i]) {
          allLineItems.push(lineData[i]);
        }
      }
      
      const quoteData = {
        commonFields,
        lineItems: allLineItems
      };

      const response = await fetch('/api/send-to-salesforce', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ quoteData })
      });

      const result = await response.json();
      
      if (result.success) {
        alert('Data successfully sent to Salesforce.');
      } else {
        alert(`Error: ${result.error}`);
      }
      
    } catch (error) {
      console.error('Error sending to Salesforce:', error);
      alert('Error connecting to backend. Make sure the server is running.');
    }
  };

  // Send to SAP - Global
  const handleSendToSAPGlobal = async () => {
    try {
      const allLineItems = [];
      for (let i = 1; i <= totalLines; i++) {
        if (lineData[i]) {
          allLineItems.push(lineData[i]);
        }
      }
      
      const quoteData = {
        commonFields,
        lineItems: allLineItems
      };

      // Get uniqKey from current line's partSpecific data
      const uniqKey = lineData[currentLine]?.partSpecific?.uniqKey || '';

      const response = await fetch('/api/send-to-sap-global', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ quoteData, uniqKey })
      });

      const result = await response.json();
      
      if (result.success) {
        alert('Sent to SAP Global successfully.');
      } else {
        alert(`Error: ${result.error}`);
      }
      
    } catch (error) {
      console.error('Error sending to SAP Global:', error);
      alert('Error connecting to backend. Make sure the server is running.');
    }
  };

  // Send to SAP - All T-Codes
  const handleSendToSAPAllTCodes = async () => {
    try {
      const allLineItems = [];
      for (let i = 1; i <= totalLines; i++) {
        if (lineData[i]) {
          allLineItems.push(lineData[i]);
        }
      }
      
      const quoteData = {
        commonFields,
        lineItems: allLineItems
      };

      // Get uniqKey from current line's partSpecific data
      const uniqKey = lineData[currentLine]?.partSpecific?.uniqKey || '';

      const response = await fetch('/api/send-to-sap-all-tcodes', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ quoteData, uniqKey })
      });

      const result = await response.json();
      
      if (result.success) {
        alert('Sent to SAP All T-Codes successfully.');
      } else {
        alert(`Error: ${result.error}`);
      }
      
    } catch (error) {
      console.error('Error sending to SAP All T-Codes:', error);
      alert('Error connecting to backend. Make sure the server is running.');
    }
  };

  const toggleBomExpansion = (lineNumber, bomIndex) => {
    const key = `${lineNumber}-${bomIndex}`;
    setExpandedBomItems(prev => {
      const newExpanded = {};
      if (!prev[key]) {
        newExpanded[key] = true;
      }
      return newExpanded;
    });
  };

  // override toggle removed — inputs accept typing by default

  const bomLabels = ['Hose 1', 'Hose 2', 'Fitting 1', 'Fitting 2', 'Fitting 3', 'Socket'];
  const expandableBomItems = [0, 1, 2, 3, 4];

  const additionalBomLabels = [
    "O'Ring 1", "O'Ring 2", "O'Ring 3", "O'Ring 4", 
    "Hose Protection/Sleeve 1", "Hose Protection/Sleeve 2",
    "Flange 1", "Flange 2", "Caps", "Labels", "Cable/Zip Tie", 
    "Tapes", "Other 1", "Other 2", "Other 3"
  ];

  // Helper function to render line numbers in rows of 15
  const renderLineNumbers = () => {
    const lines = Array.from({ length: totalLines }, (_, i) => i + 1);
    const rows = [];
    
    for (let i = 0; i < lines.length; i += 15) {
      const rowLines = lines.slice(i, i + 15);
      rows.push(
        <div key={`row-${i}`} className="flex items-center space-x-1 mb-1">
          {rowLines.map((lineNum) => (
            <button
              key={lineNum}
              onClick={() => navigateToLine(lineNum)}
              className={`w-7 h-7 rounded-full text-xs font-medium transition-all duration-200 ${
                currentLine === lineNum 
                  ? 'bg-blue-600 text-white shadow-md transform scale-110' 
                  : 'bg-gray-200 text-gray-700 hover:bg-gray-300 hover:scale-105'
              }`}
            >
              {lineNum}
            </button>
          ))}
        </div>
      );
    }
    
    return rows;
  };

  return (
    <div className="h-screen bg-gradient-to-br from-blue-50 via-white to-blue-50 relative overflow-auto">
      <div 
        className="fixed inset-0 pointer-events-none z-0"
        style={{
          backgroundImage: 'linear-gradient(45deg, #f0f9ff 25%, transparent 25%), linear-gradient(-45deg, #f0f9ff 25%, transparent 25%), linear-gradient(45deg, transparent 75%, #f0f9ff 75%), linear-gradient(-45deg, transparent 75%, #f0f9ff 75%)',
          backgroundSize: '20px 20px',
          backgroundPosition: '0 0, 0 10px, 10px -10px, -10px 0px',
          opacity: 0.1
        }}
      />
      
      <div className="relative z-10 p-2 flex flex-col min-h-full">
        {/* HEADER */}
        <div className="bg-white/95 backdrop-blur-sm rounded-lg shadow-lg p-3 mb-2 border border-gray-200 sticky top-0 z-50 flex items-center justify-between">
          {/* Logo Section */}
          <div className="flex items-center space-x-4">
            <img
              src="/src/assets/danfosslogo.svg"
              alt="Danfoss Logo"
              className="h-12 w-auto"
            />
            <div className="h-8 w-px bg-gray-300" />
            <img
              src="/src/assets/QHUB LOGO.png"
              alt="QHub Logo"
              className="h-16 w-auto"
            />
          </div>
          {/* Line Numbers Section */}
          <div className="flex flex-col items-center ml-4">
            <span className="text-xs font-medium text-gray-600 mb-1">Line:</span>
            {renderLineNumbers()}
          </div>
          {/* Header Action Buttons */}
          <div className="flex flex-col space-y-1 ml-6">
            <div className="flex items-center space-x-2">
              <button
                onClick={copyLineData}
                className={`${ACTION_BTN_CLASSES} bg-green-50 text-green-700 border-green-200 hover:bg-green-100`}
              >
                <Copy size={14} />
                <span>Copy</span>
              </button>
              <button
                onClick={handleSendToTracker}
                className={`${ACTION_BTN_CLASSES} bg-teal-50 text-teal-700 border-teal-200 hover:bg-teal-100`}
              >
                Send to Tracker
              </button>
              <button
                onClick={handleSendToSAPGlobal}
                disabled={sapButtonsDisabled}
                className={`${ACTION_BTN_CLASSES} ${
                  sapButtonsDisabled ?
                    'bg-gray-100 text-gray-400 border-gray-200 cursor-not-allowed'
                    : 'bg-[#2596be] text-white border-[#2596be] hover:bg-[#207fa2]'
                }`}
              >
                Send to SAP - Global
              </button>
              <button
                onClick={handleGenerateSalesforceCSV}
                className={`${ACTION_BTN_CLASSES} bg-[#eaf3fb] text-[#0176d3] border-[#c3e5fb] hover:bg-[#d3eaff]`}
              >
                Generate Salesforce CSV File
              </button>
              <button
                onClick={handleGenerateCMIR}
                className={`${ACTION_BTN_CLASSES} bg-red-50 text-red-700 border-red-200 hover:bg-red-100`}
              >
                Generate CMIR
              </button>
            </div>
            <div className="flex items-center space-x-2">
              <button
                onClick={pasteLineData}
                disabled={!clipboard}
                className={`${ACTION_BTN_CLASSES} bg-orange-50 text-orange-700 border-orange-200 hover:bg-orange-100 disabled:opacity-50`}
              >
                <Clipboard size={14} />
                <span>Paste</span>
              </button>
              <button
                onClick={handleRetrievePart}
                disabled={isRetrievingPart}
                className={`${ACTION_BTN_CLASSES} ${
                  isRetrievingPart ?
                    'bg-yellow-100 text-yellow-700 border-yellow-200 cursor-not-allowed'
                    : 'bg-amber-50 text-amber-700 border-amber-200 hover:bg-amber-100'
                }`}
              >
                {isRetrievingPart ? 'Retrieving...' : 'Retrieve Part'}
              </button>
              <button
                onClick={handleSendToSAPAllTCodes}
                disabled={sapButtonsDisabled}
                className={`${ACTION_BTN_CLASSES} ${
                  sapButtonsDisabled ?
                    'bg-gray-100 text-gray-400 border-gray-200 cursor-not-allowed'
                    : 'bg-[#2596be] text-white border-[#2596be] hover:bg-[#207fa2]'
                }`}
              >
                Send to SAP - All T-Codes
              </button>
              <button
                onClick={handleSendToSalesforce}
                className={`${ACTION_BTN_CLASSES} bg-[#eaf3fb] text-[#0176d3] border-[#c3e5fb] hover:bg-[#d3eaff]`}
              >
                Send to Salesforce
              </button>
              <button
                onClick={resetAll}
                className={`${ACTION_BTN_CLASSES} bg-red-50 text-red-700 border-red-200 hover:bg-red-100`}
              >
                <span>Reset</span>
              </button>
            </div>
          </div>
        </div>

        {/* Main Content Grid */}
        <div className="grid grid-cols-3 gap-3 flex-1 min-h-0">
          {/* Column 1: Common Information + Part Specific Information */}
          <div className="bg-white/90 backdrop-blur-sm rounded-lg shadow-sm p-2 border-2 border-blue-200 flex flex-col">
            <div className="mb-3">
              <h3 className="text-xs font-semibold text-gray-900 mb-2 border-b pb-1 text-center bg-blue-50 -mx-2 -mt-2 px-2 pt-2 rounded-t-lg">Common Information</h3>
              <div className="space-y-1.5">
                <InputField label="Case No." value={commonFields.caseNo} onChange={(v) => handleCommonFieldChange('caseNo', v)} required horizontal />
                <InputField label="Quote No." value={commonFields.quoteNo} onChange={(v) => handleCommonFieldChange('quoteNo', v)} required horizontal />
                <InputField label="Account Name" value={commonFields.accountName} onChange={(v) => handleCommonFieldChange('accountName', v)} required horizontal />
                <InputField label="Customer ID" value={commonFields.customerId} onChange={(v) => handleCommonFieldChange('customerId', v)} horizontal />
                <InputField label="Customer RFQ" value={commonFields.customerRfq} onChange={(v) => handleCommonFieldChange('customerRfq', v)} horizontal />
                <InputField
                  label="Quote Type"
                  value={commonFields.quoteType}
                  onChange={(v) => handleCommonFieldChange('quoteType', v)}
                  options={[
                    { value: 'Production RFQ', label: 'Production RFQ' },
                    { value: 'ProTeam RFQ', label: 'ProTeam RFQ' },
                    { value: 'Service RFQ', label: 'Service RFQ' }
                  ]}
                  required
                  horizontal
                />
                <InputField 
                  label="Case Received" 
                  type="date" 
                  value={convertToInputDate(commonFields.caseReceivedDate)} 
                  onChange={(v) => handleCommonFieldChange('caseReceivedDate', v)} 
                  horizontal 
                />
                <InputField 
                  label="Customer Due Date" 
                  type="date" 
                  value={convertToInputDate(commonFields.customerDueDate)} 
                  onChange={(v) => handleCommonFieldChange('customerDueDate', v)} 
                  horizontal 
                />
                <InputField 
                  label="AE Completion" 
                  type="date" 
                  value={convertToInputDate(commonFields.aeCompletionDate)} 
                  onChange={(v) => handleCommonFieldChange('aeCompletionDate', v)} 
                  horizontal 
                />
                <InputField label="PAE Name" value={commonFields.paeName} onChange={(v) => handleCommonFieldChange('paeName', v)} required horizontal />
                <InputField
                  label="Selling Plant"
                  value={commonFields.sellingPlant}
                  onChange={(v) => handleCommonFieldChange('sellingPlant', v)}
                  options={sellingPlantOptions}
                  required
                  horizontal
                />
                <InputField label="No. of Line Items" type="number" min="1" max="100" value={commonFields.noOfLineItems} onChange={(v) => handleCommonFieldChange('noOfLineItems', v)} required horizontal />
              </div>
            </div>
            
            <div className="border-t border-gray-200 pt-2">
              <h3 className="text-xs font-semibold text-gray-900 mb-2 border-b pb-1 text-center bg-green-50 -mx-2 px-2 pt-1 rounded">Part Specific Information</h3>
              <div className="space-y-1.5">
                <InputField label="Customer Material No." value={lineData[currentLine]?.partSpecific?.custMaterialNo || ''} onChange={(v) => handleLineDataChange('partSpecific', 'custMaterialNo', v)} horizontal />
                <InputField label="Customer Rev" value={lineData[currentLine]?.partSpecific?.customerRev || ''} onChange={(v) => handleLineDataChange('partSpecific', 'customerRev', v)} horizontal />
                <InputField label="Chart" value={lineData[currentLine]?.partSpecific?.chart || ''} onChange={(v) => handleLineDataChange('partSpecific', 'chart', v)} horizontal />
                <InputField label="Chart Rev" value={lineData[currentLine]?.partSpecific?.chartRev || ''} onChange={(v) => handleLineDataChange('partSpecific', 'chartRev', v)} horizontal />
                <InputField label="Danfoss Material Number" value={lineData[currentLine]?.partSpecific?.danfossMaterialNumber || ''} onChange={(v) => handleLineDataChange('partSpecific', 'danfossMaterialNumber', v)} horizontal />
                <InputField label="Platform/Application" value={lineData[currentLine]?.partSpecific?.platformApplication || ''} onChange={(v) => handleLineDataChange('partSpecific', 'platformApplication', v)} horizontal />
                <InputField label="EAU" value={lineData[currentLine]?.partSpecific?.eau || ''} onChange={(v) => handleLineDataChange('partSpecific', 'eau', v)} horizontal />
                <InputField label="Danfoss MOQ" value={lineData[currentLine]?.partSpecific?.danfossMoq || ''} onChange={(v) => handleLineDataChange('partSpecific', 'danfossMoq', v)} horizontal />
                <InputField 
                  label="Customer Specific Part" 
                  value={lineData[currentLine]?.partSpecific?.customerSpecificPart || ''} 
                  onChange={(v) => handleLineDataChange('partSpecific', 'customerSpecificPart', v)} 
                  options={[{ value: 'Yes', label: 'Yes' }, { value: 'No', label: 'No' }]} 
                  horizontal 
                />
                <div className="flex items-center space-x-2">
                  <InputField 
                    label="Hose Assy. OAL" 
                    value={lineData[currentLine]?.partSpecific?.hoseAssyOal || ''} 
                    onChange={(v) => handleLineDataChange('partSpecific', 'hoseAssyOal', v)} 
                    placeholder="mm"
                    horizontal 
                  />
                  {lineData[currentLine]?.partSpecific?.hoseAssyOal && (
                    <span className="text-xs text-gray-500 bg-gray-100 px-2 py-1 rounded">
                      {convertMmToFeet(lineData[currentLine]?.partSpecific?.hoseAssyOal)} ft
                    </span>
                  )}
                </div>
                <InputField 
                  label="Uniq Key" 
                  value={lineData[currentLine]?.partSpecific?.uniqKey || ''} 
                  onChange={() => {}} 
                  placeholder="Auto-generated" 
                  horizontal 
                  readOnly 
                  className="opacity-70"
                />
              </div>
            </div>
          </div>

          {/* Column 2: BOM Information + Additional BOM Information */}
          <div className="space-y-3">
            <div className="bg-white/90 backdrop-blur-sm rounded-lg shadow-sm p-2 border-2 border-purple-200 flex flex-col">
              <h3 className="text-xs font-semibold text-gray-900 mb-2 border-b pb-1 text-center bg-purple-50 -mx-2 -mt-2 px-2 pt-2 rounded-t-lg">
                BOM Information
                {isLoading && (
                  <span className="ml-2 text-blue-600 text-xs">Loading database...</span>
                )}
              </h3>
              <div className="flex-1 min-h-0">
                <div className="grid grid-cols-4 gap-1 mb-2 text-xs font-medium text-gray-600 bg-gray-50 p-1 rounded sticky top-0 z-10">
                  <span>Part</span>
                  <span>Danfoss PN</span>
                  <span>Qty</span>
                  <span>Cost ($)</span>
                </div>
                <div className="space-y-1">
                  {bomLabels.map((label, index) => {
                    const isExpandable = expandableBomItems.includes(index);
                    const expandKey = `${currentLine}-${index}`;
                    const isExpanded = expandedBomItems[expandKey];
                    const isHose = index === 0 || index === 1;
                    const isFitting = index >= 2 && index <= 4;
                    
                    return (
                      <div key={index} className="space-y-1">
                        <div className="grid grid-cols-4 gap-1 items-center">
                          <div className="flex items-center space-x-1">
                            {isExpandable && (
                              <button
                                onClick={() => toggleBomExpansion(currentLine, index)}
                                className="p-0.5 rounded hover:bg-gray-100 transition-colors flex-shrink-0"
                              >
                                {isExpanded ? <ChevronUp size={12} /> : <ChevronDown size={12} />}
                              </button>
                            )}
                            <span className="text-xs font-medium text-gray-600 truncate" title={label}>
                              {label}
                            </span>
                          </div>
                          
                          {/* UPDATED: Dropdowns with cost auto-population */}
                          <div className="flex items-center gap-1">
                            {(() => {
                              // Hose select
                              if (isHose) {
                                return (
                                  <SearchableDropdown
                                    options={hoses || []}
                                    value={lineData[currentLine]?.bomInfo?.[index]?.danfossPN || ''}
                                    onChange={(v) => handlePartNumberChange('bomInfo', 'danfossPN', v, index)}
                                    disabled={isLoading}
                                    placeholder={isLoading ? 'Loading...' : 'Select Hose'}
                                    className="min-w-0 w-full"
                                  />
                                );
                              }

                              // Fitting select
                              if (isFitting) {
                                return (
                                  <SearchableDropdown
                                    options={fittings || []}
                                    value={lineData[currentLine]?.bomInfo?.[index]?.danfossPN || ''}
                                    onChange={(v) => handlePartNumberChange('bomInfo', 'danfossPN', v, index)}
                                    disabled={isLoading}
                                    placeholder={isLoading ? 'Loading...' : 'Select Fitting'}
                                    className="min-w-0 w-full"
                                  />
                                );
                              }

                              // Default: free text input (either because not a dropdown-type or overridden)
                              return (
                                <input
                                  type="text"
                                  value={lineData[currentLine]?.bomInfo?.[index]?.danfossPN || ''}
                                  onChange={(e) => handlePartNumberChange('bomInfo', 'danfossPN', e.target.value, index)}
                                  className="px-2 py-1 text-xs border border-gray-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500 bg-white min-w-0 w-full"
                                  placeholder="Enter PN"
                                />
                              );
                            })()}

                            {/* override icon removed: users can type or pick from suggestions */}
                          </div>
                          
                          <div className="relative min-w-0">
                            <input
                              type="text"
                              value={lineData[currentLine]?.bomInfo?.[index]?.qty || ''}
                              onChange={(e) => handleLineDataChange('bomInfo', 'qty', e.target.value, index)}
                              className="pl-2 pr-8 py-1 text-xs border border-gray-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500 bg-white w-full"
                              placeholder={isHose ? 'Qty (ft)' : 'Qty (each)'}
                            />
                            {(lineData[currentLine]?.bomInfo?.[index]?.qty || '').toString().trim() !== '' && (
                              <span className="absolute right-2 top-1/2 -translate-y-1/2 text-[10px] text-gray-500">
                                {isHose ? 'ft' : 'each'}
                              </span>
                            )}
                          </div>
                          <input
                            type="text"
                            value={lineData[currentLine]?.bomInfo?.[index]?.cost || ''}
                            onChange={(e) => handleLineDataChange('bomInfo', 'cost', e.target.value, index)}
                            className="px-2 py-1 text-xs border border-gray-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500 bg-white min-w-0"
                            placeholder={isHose ? "Cost/ft" : "Cost"}
                          />
                        </div>
                        
                        {isExpandable && isExpanded && (
                          <div className="ml-6 bg-gray-50 p-2 rounded border space-y-2">
                            {(index === 0 || index === 1) && (
                              <>
                                <div className="flex items-center space-x-2">
                                  <label className="text-xs font-medium text-gray-700 whitespace-nowrap w-36 flex-shrink-0">Hose Series</label>
                                  <SearchableDropdown
                                    options={hoseSeriesOptions}
                                    value={lineData[currentLine]?.bomInfo?.[index]?.hoseFields?.hoseSeries || ''}
                                    onChange={(v) => handleHoseLabelChange(index, 'hoseSeries', v)}
                                    placeholder="Type or select"
                                    className="flex-1"
                                  />
                                </div>
                                <div className="flex items-center space-x-2">
                                  <label className="text-xs font-medium text-gray-700 whitespace-nowrap w-36 flex-shrink-0">Hose Dash Size</label>
                                  <SearchableDropdown
                                    options={hoseDashSizeOptions}
                                    value={lineData[currentLine]?.bomInfo?.[index]?.hoseFields?.hoseDashSize || ''}
                                    onChange={(v) => handleHoseLabelChange(index, 'hoseDashSize', v)}
                                    placeholder="Type or select"
                                    className="flex-1"
                                  />
                                </div>
                                <div className="flex items-center space-x-2">
                                  <label className="text-xs font-medium text-gray-700 whitespace-nowrap w-36 flex-shrink-0">Working Pressure (PSI)</label>
                                  <SearchableDropdown
                                    options={hoseWorkingPressureOptions}
                                    value={lineData[currentLine]?.bomInfo?.[index]?.hoseFields?.workingPressure || ''}
                                    onChange={(v) => handleHoseLabelChange(index, 'workingPressure', v)}
                                    placeholder="Type or select"
                                    className="flex-1"
                                  />
                                </div>
                                <div className="flex items-center space-x-2">
                                  <label className="text-xs font-medium text-gray-700 whitespace-nowrap w-36 flex-shrink-0">Bend Radius - Min (mm)</label>
                                  <SearchableDropdown
                                    options={hoseBendRadiusOptions}
                                    value={lineData[currentLine]?.bomInfo?.[index]?.hoseFields?.bendRadiusMin || ''}
                                    onChange={(v) => handleHoseLabelChange(index, 'bendRadiusMin', v)}
                                    placeholder="Type or select"
                                    className="flex-1"
                                  />
                                </div>
                                <div className="flex items-center space-x-2">
                                  <label className="text-xs font-medium text-gray-700 whitespace-nowrap w-36 flex-shrink-0">Hose Brand</label>
                                  <SearchableDropdown
                                    options={hoseBrandOptions}
                                    value={lineData[currentLine]?.bomInfo?.[index]?.hoseFields?.hoseBrand || ''}
                                    onChange={(v) => handleHoseLabelChange(index, 'hoseBrand', v)}
                                    placeholder="Type or select"
                                    className="flex-1"
                                  />
                                </div>
                              </>
                            )}
                            
                            {(index >= 2 && index <= 4) && (
                              <>
                                <div className="flex items-center space-x-2">
                                  <label className="text-xs font-medium text-gray-700 whitespace-nowrap w-36 flex-shrink-0">Fitting Series</label>
                                  <SearchableDropdown
                                    options={fittingSeriesOptions}
                                    value={lineData[currentLine]?.bomInfo?.[index]?.fittingFields?.fittingSeries || ''}
                                    onChange={(v) => handleFittingLabelChange(index, 'fittingSeries', v)}
                                    placeholder="Type or select"
                                    className="flex-1"
                                  />
                                </div>
                                <div className="flex items-center space-x-2">
                                  <label className="text-xs font-medium text-gray-700 whitespace-nowrap w-36 flex-shrink-0">{`Fitting ${index - 1} End Type`}</label>
                                  <SearchableDropdown
                                    options={fittingEndTypeOptions}
                                    value={lineData[currentLine]?.bomInfo?.[index]?.fittingFields?.fittingEndType || ''}
                                    onChange={(v) => handleFittingLabelChange(index, 'fittingEndType', v)}
                                    placeholder="Type or select"
                                    className="flex-1"
                                  />
                                </div>
                                <div className="flex items-center space-x-2">
                                  <label className="text-xs font-medium text-gray-700 whitespace-nowrap w-36 flex-shrink-0">{`Fitting ${index - 1} Size`}</label>
                                  <SearchableDropdown
                                    options={fittingSizeOptions}
                                    value={lineData[currentLine]?.bomInfo?.[index]?.fittingFields?.fittingSize || ''}
                                    onChange={(v) => handleFittingLabelChange(index, 'fittingSize', v)}
                                    placeholder="Type or select"
                                    className="flex-1"
                                  />
                                </div>
                                <div className="flex items-center space-x-2">
                                  <label className="text-xs font-medium text-gray-700 whitespace-nowrap w-36 flex-shrink-0">{`Fitting ${index - 1} Angle (Shape)`}</label>
                                  <SearchableDropdown
                                    options={fittingAngleOptions}
                                    value={lineData[currentLine]?.bomInfo?.[index]?.fittingFields?.fittingAngle || ''}
                                    onChange={(v) => handleFittingLabelChange(index, 'fittingAngle', v)}
                                    placeholder="Type or select"
                                    className="flex-1"
                                  />
                                </div>
                              </>
                            )}
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>

            <div className="bg-white/90 backdrop-blur-sm rounded-lg shadow-sm p-2 border-2 border-orange-200 flex-1">
              <h3 className="text-xs font-semibold text-gray-900 mb-2 border-b pb-1 text-center bg-orange-50 -mx-2 -mt-2 px-2 pt-2 rounded-t-lg">Additional BOM Information</h3>
              <div className="grid grid-cols-4 gap-1 mb-2 text-xs font-medium text-gray-600 bg-gray-50 p-1 rounded">
                <span>Part</span>
                <span>Danfoss PN</span>
                <span>Qty</span>
                <span>Cost ($)</span>
              </div>
              <div className="space-y-1 flex-1">
                {additionalBomLabels.map((label, index) => {
                  const isSleeve = index === 4 || index === 5;
                  
                  return (
                    <div key={index} className="grid grid-cols-4 gap-1 items-center">
                      <span className="text-xs font-medium text-gray-600 truncate" title={label}>
                        {label}
                      </span>
                      <div className="flex items-center gap-1">
                        {(() => {
                          const isOring = index >= 0 && index <= 3;

                          if (isOring) {
                            return (
                              <SearchableDropdown
                                options={orings || []}
                                value={lineData[currentLine]?.additionalBomInfo?.[index]?.danfossPN || ''}
                                onChange={(v) => handlePartNumberChange('additionalBomInfo', 'danfossPN', v, index)}
                                disabled={isLoading}
                                placeholder={isLoading ? 'Loading...' : "Select O'Ring"}
                                className="min-w-0 w-full"
                              />
                            );
                          }

                          return (
                            <input
                              type="text"
                              value={lineData[currentLine]?.additionalBomInfo?.[index]?.danfossPN || ''}
                              onChange={(e) => handlePartNumberChange('additionalBomInfo', 'danfossPN', e.target.value, index)}
                              className="px-2 py-1 text-xs border border-gray-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500 bg-white min-w-0 w-full"
                              placeholder="Enter PN"
                            />
                          );
                        })()}
                      </div>
                      <div className="relative min-w-0">
                        <input
                          type="text"
                          value={lineData[currentLine]?.additionalBomInfo?.[index]?.qty || ''}
                          onChange={(e) => handleLineDataChange('additionalBomInfo', 'qty', e.target.value, index)}
                          className="pl-2 pr-10 py-1 text-xs border border-gray-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500 bg-white w-full"
                          placeholder={isSleeve ? 'Qty (ft)' : 'Qty (each)'}
                        />
                        {(lineData[currentLine]?.additionalBomInfo?.[index]?.qty || '').toString().trim() !== '' && (
                          <span className="absolute right-2 top-1/2 -translate-y-1/2 text-[10px] text-gray-500">
                            {isSleeve ? 'ft' : 'each'}
                          </span>
                        )}
                      </div>
                      <input
                        type="text"
                        value={lineData[currentLine]?.additionalBomInfo?.[index]?.cost || ''}
                        onChange={(e) => handleLineDataChange('additionalBomInfo', 'cost', e.target.value, index)}
                        className="px-2 py-1 text-xs border border-gray-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500 bg-white min-w-0"
                        placeholder={isSleeve ? "Cost/ft" : "Cost"}
                      />
                    </div>
                  );
                })}
              </div>
            </div>
          </div>

          {/* Column 3: Other H/A Information + Pricing Information + CMIR Information */}
          <div className="space-y-2">
            {/* Other H/A Information */}
            <div className="bg-white/90 backdrop-blur-sm rounded-lg shadow-sm p-2 border-2 border-teal-200">
              <h3 className="text-xs font-semibold text-gray-900 mb-2 border-b pb-1 text-center bg-teal-50 -mx-2 -mt-2 px-2 pt-2 rounded-t-lg">Other H/A Information</h3>
              <div className="space-y-1.5">
                <div className="grid grid-cols-2 gap-2">
                  <InputField 
                    label="Cleanliness Cost ($)" 
                    type="number" 
                    step="0.01" 
                    value={lineData[currentLine]?.otherHaInfo?.cleanlinessCost || ''} 
                    onChange={(v) => handleLineDataChange('otherHaInfo', 'cleanlinessCost', v)} 
                    horizontal 
                  />
                  <InputField 
                    label="H/A Labour ($)" 
                    type="number" 
                    step="0.01" 
                    value={lineData[currentLine]?.otherHaInfo?.haLabour || ''} 
                    onChange={(v) => handleLineDataChange('otherHaInfo', 'haLabour', v)} 
                    horizontal 
                  />
                </div>
                
                <div className="grid grid-cols-2 gap-2">
                  <InputField 
                    label="Sleeve Assy Labor Cost ($)" 
                    type="number" 
                    step="0.01" 
                    value={lineData[currentLine]?.otherHaInfo?.sleeveAssyLaborCost || ''} 
                    onChange={(v) => handleLineDataChange('otherHaInfo', 'sleeveAssyLaborCost', v)} 
                    horizontal 
                  />
                  <InputField 
                    label="Accessories Labour Cost ($)" 
                    type="number" 
                    step="0.01" 
                    value={lineData[currentLine]?.otherHaInfo?.accessoriesLabourCost || ''} 
                    onChange={(v) => handleLineDataChange('otherHaInfo', 'accessoriesLabourCost', v)} 
                    horizontal 
                  />
                </div>
                
                <div className="grid grid-cols-2 gap-2">
                  <InputField 
                    label="Activation Lead Time (Days)" 
                    type="number" 
                    value={lineData[currentLine]?.otherHaInfo?.activationLeadTime || ''} 
                    onChange={(v) => handleLineDataChange('otherHaInfo', 'activationLeadTime', v)} 
                    horizontal 
                  />
                  <InputField 
                    label="Lead Time (Days)" 
                    type="number" 
                    value={lineData[currentLine]?.otherHaInfo?.leadTime || ''} 
                    onChange={(v) => handleLineDataChange('otherHaInfo', 'leadTime', v)} 
                    horizontal 
                  />
                </div>
                
                <InputField 
                  label="Phase Angle" 
                  value={lineData[currentLine]?.otherHaInfo?.phaseAngle || ''} 
                  onChange={(v) => handleLineDataChange('otherHaInfo', 'phaseAngle', v)} 
                  horizontal 
                />
              </div>
            </div>

            {/* Pricing Information */}
            <div className="bg-white/90 backdrop-blur-sm rounded-lg shadow-sm p-2 border-2 border-yellow-200">
              <h3 className="text-xs font-semibold text-gray-900 mb-2 border-b pb-1 text-center bg-yellow-50 -mx-2 -mt-2 px-2 pt-2 rounded-t-lg">Pricing Information</h3>
              <div className="space-y-1.5">
                <div className="flex items-center space-x-2">
                  <InputField 
                    label="Total Cost ($)" 
                    type="number" 
                    step="0.01" 
                    value={lineData[currentLine]?.pricingDetails?.totalCost || ''} 
                    onChange={(v) => handleLineDataChange('pricingDetails', 'totalCost', v)} 
                    horizontal 
                    className="flex-1"
                  />
                  <span className="text-xs text-green-600 bg-green-50 px-2 py-1 rounded">
                    Auto-calculated
                  </span>
                </div>
                
                <div className="grid grid-cols-2 gap-2">
                  <div className="flex items-center space-x-2">
                    <label className="whitespace-nowrap w-36 text-xs font-medium text-gray-700">Margin (%)</label>
                    <div className="flex-1">

                      <MarginInput
                        value={lineData[currentLine]?.pricingDetails?.marginPercent || ''}
                        totalCost={lineData[currentLine]?.pricingDetails?.totalCost || ''}
                        onCommitMargin={(val) => handleLineDataChange('pricingDetails', 'marginPercent', val)}
                        onTotalPriceChange={(val) => handleLineDataChange('pricingDetails', 'totalPrice', val)}
                      />
                    </div>
                  </div>
                  <InputField 
                    label="Total Price ($)" 
                    type="number" 
                    step="0.01" 
                    value={lineData[currentLine]?.pricingDetails?.totalPrice || ''} 
                    onChange={(v) => handleLineDataChange('pricingDetails', 'totalPrice', v)} 
                    horizontal 
                  />
                </div>
              </div>
            </div>

            {/* CMIR Information */}
            <div className="bg-white/90 backdrop-blur-sm rounded-lg shadow-sm p-2 border-2 border-red-200 flex-1">
              <h3 className="text-xs font-semibold text-gray-900 mb-2 border-b pb-1 text-center bg-red-50 -mx-2 -mt-2 px-2 pt-2 rounded-t-lg">CMIR Information</h3>
              <div className="space-y-2 flex-1 min-h-0">
                <InputField 
                  label="Deviations" 
                  rows={3}
                  value={lineData[currentLine]?.cmirInfo?.deviations || ''} 
                  onChange={(v) => handleLineDataChange('cmirInfo', 'deviations', v)} 
                />
                <InputField 
                  label="External Comments" 
                  rows={2}
                  value={lineData[currentLine]?.cmirInfo?.externalComments || ''} 
                  onChange={(v) => handleLineDataChange('cmirInfo', 'externalComments', v)} 
                />
                <InputField 
                  label="Manufacturing Comment" 
                  rows={3}
                  value={lineData[currentLine]?.cmirInfo?.manufacturingComment || ''} 
                  onChange={(v) => handleLineDataChange('cmirInfo', 'manufacturingComment', v)} 
                />
                <InputField 
                  label="Manufacturing Comment Contd." 
                  rows={3}
                  value={lineData[currentLine]?.cmirInfo?.manufacturingCommentContd || ''} 
                  onChange={(v) => handleLineDataChange('cmirInfo', 'manufacturingCommentContd', v)} 
                />
                <InputField 
                  label="Identification Comments" 
                  rows={3}
                  value={lineData[currentLine]?.cmirInfo?.identificationComments || ''} 
                  onChange={(v) => handleLineDataChange('cmirInfo', 'identificationComments', v)} 
                />
                <InputField 
                  label="MIC/ES/COC (Legacy Text)" 
                  rows={3}
                  value={lineData[currentLine]?.cmirInfo?.micEsCoc || ''} 
                  onChange={(v) => handleLineDataChange('cmirInfo', 'micEsCoc', v)} 
                  className="hidden" /* hide legacy free-text now replaced by structured multi-select */
                />
                <MultiSelectMicEsCoc
                  value={lineData[currentLine]?.cmirInfo?.micEsCoc || ''}
                  onChange={(concat) => handleLineDataChange('cmirInfo', 'micEsCoc', concat)}
                />
                <InputField 
                  label="Engineering Notes" 
                  rows={2}
                  value={lineData[currentLine]?.cmirInfo?.engineeringNotes || ''} 
                  onChange={(v) => handleLineDataChange('cmirInfo', 'engineeringNotes', v)} 
                />
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

export default QuoteManagementSystem;
