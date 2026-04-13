import React, { createContext, useContext, useEffect, useState } from 'react';

const ProductDataContext = createContext({
  hoses: [],
  fittings: [],
  orings: [],
  hoseCosts: {},
  oringCosts: {},
  fittingCosts: {},
  fittingDDims: {}, // map: fitting PN -> D-Dim in feet
  vwtParts: [],
  vwtPartCosts: {},
  hoseMeta: {}, // map: hose PN -> labels/meta
  fittingMeta: {}, // map: fitting PN -> labels/meta
  // Helpers
  getFittingDDimFt: () => 0,
  computeHoseQty: () => ({ hoseQtyFt: 0, oalFt: 0, totalDDimFt: 0 }),
  mmToFt: () => 0,
  getPartCost: () => '',
  getHoseMeta: () => ({}),
  getFittingMeta: () => ({}),
  findHosePnByLabels: () => '',
  findFittingPnByLabels: () => '',
  isLoading: true,
});

export const ProductDataProvider = ({ children }) => {
  const [data, setData] = useState({
    hoses: [],
    fittings: [],
    orings: [],
    hoseCosts: {},
    oringCosts: {},
    fittingCosts: {},
    fittingDDims: {},
    vwtParts: [],
    vwtPartCosts: {},
    hoseMeta: {},
    fittingMeta: {},
    isLoading: true,
  });

  useEffect(() => {
    let mounted = true;

    const fetchData = async () => {
      try {
        const res = await fetch('/api/load-product-database');
        const result = await res.json();

        if (!mounted) return;

        if (result && result.success) {
          // Support both new and legacy backend shapes:
          // - New: fittingDDims map
          // - Legacy: no dDim; treat all as 0.
          const fittingDDims = result.fittingDDims || {};

          setData(prev => ({
            ...prev,
            hoses: result.hoses || [],
            fittings: result.fittings || [],
            orings: result.orings || [],
            hoseCosts: result.hoseCosts || {},
            fittingCosts: result.fittingCosts || {},
            oringCosts: result.oringCosts || {},
            vwtParts: result.vwtParts || [],
            vwtPartCosts: result.vwtPartCosts || {},
            hoseMeta: result.hoseMeta || {},
            fittingMeta: result.fittingMeta || {},
            fittingDDims,
            isLoading: false,
          }));

          console.log(`Loaded product database: ${result.counts?.hoses || 0} hoses, ${result.counts?.fittings || 0} fittings, ${result.counts?.orings || 0} orings, ${result.counts?.vwtParts || 0} VWT`);
        } else {
          console.error('Failed to load product database:', result?.error);
          setData(prev => ({ ...prev, isLoading: false }));
        }
      } catch (error) {
        console.error('Error loading product database:', error);
        if (mounted) setData(prev => ({ ...prev, isLoading: false }));
      }
    };

    fetchData();

    return () => { mounted = false; };
  }, []);

  // Helper conversions & calculators
  const mmToFt = (mm) => {
    const n = parseFloat(mm);
    if (!isFinite(n) || n <= 0) return 0;
    return n / 304.8;
  };

  const getFittingDDimFt = (partNumber) => {
    if (!partNumber) return 0;
    return data.fittingDDims?.[partNumber] ?? 0;
  };

  // Generic cost lookup across all cost maps
  const getPartCost = (pn) => {
    if (!pn) return '';
    if (pn in data.hoseCosts) return data.hoseCosts[pn];
    if (pn in data.fittingCosts) return data.fittingCosts[pn];
    if (pn in data.oringCosts) return data.oringCosts[pn];
    if (pn in data.vwtPartCosts) return data.vwtPartCosts[pn];
    return '';
  };

  const getHoseMeta = (pn) => (pn ? (data.hoseMeta?.[pn] || {}) : {});
  const getFittingMeta = (pn) => (pn ? (data.fittingMeta?.[pn] || {}) : {});

  // Find hose PN by provided labels (match all non-empty fields)
  const findHosePnByLabels = ({ hoseSeries, hoseDashSize, workingPressurePsi, bendRadiusMinMm, hoseBrand }) => {
    const entries = Object.entries(data.hoseMeta || {});
    const matches = entries.filter(([pn, meta]) => {
      if (hoseSeries && (meta.hoseSeries || '').toString().trim() !== hoseSeries.toString().trim()) return false;
      if (hoseDashSize && (meta.hoseDashSize || '').toString().trim() !== hoseDashSize.toString().trim()) return false;
      if (workingPressurePsi && (meta.workingPressurePsi || '').toString().trim() !== workingPressurePsi.toString().trim()) return false;
      if (bendRadiusMinMm && (meta.bendRadiusMinMm || '').toString().trim() !== bendRadiusMinMm.toString().trim()) return false;
      if (hoseBrand && (meta.hoseBrand || '').toString().trim() !== hoseBrand.toString().trim()) return false;
      return true;
    }).map(([pn]) => pn);
    return matches.length === 1 ? matches[0] : '';
  };

  // Find fitting PN by provided labels (match all non-empty fields)
  const findFittingPnByLabels = ({ fittingSeries, fittingEndType, fittingSize, fittingAngle }) => {
    const entries = Object.entries(data.fittingMeta || {});
    const matches = entries.filter(([pn, meta]) => {
      if (fittingSeries && (meta.fittingSeries || '').toString().trim() !== fittingSeries.toString().trim()) return false;
      if (fittingEndType && (meta.fittingEndType || '').toString().trim() !== fittingEndType.toString().trim()) return false;
      if (fittingSize && (meta.fittingSize || '').toString().trim() !== fittingSize.toString().trim()) return false;
      if (fittingAngle && (meta.fittingAngle || '').toString().trim() !== fittingAngle.toString().trim()) return false;
      return true;
    }).map(([pn]) => pn);
    return matches.length === 1 ? matches[0] : '';
  };

  /**
   * Compute hose cut length (Hose Qty) in feet.
   * Hose Qty (ft) = Assembly OAL (ft) - sum(D-Dim ft of all provided fitting PNs)
   */
  const computeHoseQty = (oalMm, fittingPartNumbers = []) => {
    const oalFt = mmToFt(oalMm);
    if (!oalFt) return { hoseQtyFt: 0, oalFt: 0, totalDDimFt: 0 };
    let totalDDimFt = 0;
    fittingPartNumbers.forEach(pn => { totalDDimFt += getFittingDDimFt(pn); });
    const hoseQtyFt = Math.max(0, oalFt - totalDDimFt);
    return { hoseQtyFt, oalFt, totalDDimFt };
  };

  const value = {
    ...data,
    mmToFt,
    getFittingDDimFt,
    computeHoseQty,
    getPartCost,
    getHoseMeta,
    getFittingMeta,
    findHosePnByLabels,
    findFittingPnByLabels,
  };

  return (
    <ProductDataContext.Provider value={value}>
      {children}
    </ProductDataContext.Provider>
  );
};

export const useProductData = () => useContext(ProductDataContext);
