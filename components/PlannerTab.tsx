
import React, { useState, useMemo } from 'react';
import * as XLSX from 'https://esm.sh/xlsx';

interface ForecastInterval {
  hour: number;
  dayOfWeek: number;
  requiredAgents: number; // Baseline (Needed for demand)
  scheduledAgents?: number; // Constrained by concurrent cap
  capacity?: number; // Max calls handled by scheduledAgents
  avgCalls: number;
  avgAht: number;
}

type PlannerViewMode = 'baseline' | 'scheduled' | 'capacity';

const PlannerTab: React.FC<{ queueId: string }> = () => {
  const [forecast, setForecast] = useState<ForecastInterval[] | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [error, setError] = useState<string | null>(null);

  // Scenario Planning States
  const [maxConcurrentInput, setMaxConcurrentInput] = useState<number>(20);
  const [viewMode, setViewMode] = useState<PlannerViewMode>('baseline');
  const [scenariosGenerated, setScenariosGenerated] = useState(false);

  // STRICT REQUIREMENTS: Fixed Factors
  const UTILIZATION_FACTOR = 0.75; // 75% Utilization (Mandatory)
  const AVAILABILITY_FACTOR = 0.875; // 8h Shift / 1h Break (12.5% Shrinkage)

  const days = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  const hours = [9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 0, 1, 2];

  /**
   * BASELINE STAFFING CALCULATION
   */
  const calculateRequiredAgents = (callsPerHour: number, aht: number): number => {
    if (callsPerHour <= 0 || aht <= 0) return 2; 
    const intensity = (callsPerHour * aht) / 3600;
    const agentsFloor = intensity / UTILIZATION_FACTOR;
    const headcountWithBreaks = Math.ceil(agentsFloor / AVAILABILITY_FACTOR);
    return Math.max(headcountWithBreaks, 2);
  };

  /**
   * SCENARIO CALCULATION LOGIC (Linear Scaling based on Max Concurrent)
   */
  const handleGenerateScenarios = () => {
    if (!forecast) return;
    const peakRequired = Math.max(...forecast.map(i => i.requiredAgents));
    if (peakRequired === 0) return;
    
    // Multiplier logic to scale requirement to match the concurrent cap
    const multiplier = maxConcurrentInput / peakRequired;
    
    const updatedForecast = forecast.map(i => {
      const scheduled = Math.ceil(i.requiredAgents * multiplier);
      const maxCallsPerAgent = (3600 * UTILIZATION_FACTOR) / (i.avgAht || 300);
      const capacity = i.avgAht > 0 ? Math.floor(scheduled * maxCallsPerAgent) : 0;
      return { ...i, scheduledAgents: scheduled, capacity: capacity };
    });
    setForecast(updatedForecast);
    setScenariosGenerated(true);
    setViewMode('scheduled');
  };

  /**
   * HEAT MAP COLOR LOGIC (Red-Yellow-Green)
   */
  const getHeatMapColor = (val: number, min: number, max: number) => {
    if (max === min) return '#10b981'; 
    const ratio = Math.max(0, Math.min(1, (val - min) / (max - min)));
    let r, g, b;
    if (ratio < 0.5) {
      const factor = ratio * 2;
      r = Math.round(16 + (250 - 16) * factor);
      g = Math.round(185 + (204 - 185) * factor);
      b = Math.round(129 + (21 - 129) * factor);
    } else {
      const factor = (ratio - 0.5) * 2;
      r = Math.round(250 + (239 - 250) * factor);
      g = Math.round(204 + (68 - 204) * factor);
      b = Math.round(21 + (68 - 21) * factor);
    }
    return `rgb(${r}, ${g}, ${b})`;
  };

  const getStatsForMode = (mode: PlannerViewMode) => {
    if (!forecast) return { min: 0, max: 0 };
    const values = forecast.map(i => {
      if (mode === 'baseline') return i.requiredAgents;
      if (mode === 'scheduled') return i.scheduledAgents || 0;
      return i.capacity || 0;
    });
    return { min: Math.min(...values), max: Math.max(...values) };
  };

  const currentStats = useMemo(() => getStatsForMode(viewMode), [forecast, viewMode]);

  const dayTotals = useMemo(() => {
    if (!forecast) return Array(7).fill(0);
    return days.map((_, dow) => {
      return forecast
        .filter(i => i.dayOfWeek === dow)
        .reduce((sum, i) => {
          if (viewMode === 'baseline') return sum + (i.requiredAgents || 0);
          if (viewMode === 'scheduled') return sum + (i.scheduledAgents || 0);
          return sum + (i.capacity || 0);
        }, 0);
    });
  }, [forecast, viewMode]);

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setIsProcessing(true);
    setError(null);
    setScenariosGenerated(false);
    setViewMode('baseline');
    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const data = new Uint8Array(event.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const callsSheet = workbook.Sheets['Calls'] || workbook.Sheets[workbook.SheetNames[0]];
        const ahtSheet = workbook.Sheets['AHT'] || workbook.Sheets[workbook.SheetNames[1]];
        if (!callsSheet || !ahtSheet) throw new Error('Could not find required tabs.');
        const callsData: any[][] = XLSX.utils.sheet_to_json(callsSheet, { header: 1 });
        const ahtData: any[][] = XLSX.utils.sheet_to_json(ahtSheet, { header: 1 });
        const intervals: ForecastInterval[] = [];
        for (let dow = 0; dow < 7; dow++) {
          hours.forEach((h) => {
            const row = callsData.find(r => r[0] == h);
            const ahtRow = ahtData.find(r => r[0] == h);
            if (row && ahtRow) {
              const avgCalls = (Number(row[dow + 1]) + Number(row[dow + 8])) / 2 || 0;
              const avgAht = (Number(ahtRow[dow + 1]) + Number(ahtRow[dow + 8])) / 2 || 0;
              intervals.push({ hour: h, dayOfWeek: dow, requiredAgents: calculateRequiredAgents(avgCalls, avgAht), avgCalls, avgAht });
            }
          });
        }
        setForecast(intervals);
      } catch (err: any) { setError(err.message); } finally { setIsProcessing(false); }
    };
    reader.readAsArrayBuffer(file);
  };

  const exportToExcel = () => {
    if (!forecast) return;
    const workbook = XLSX.utils.book_new();

    const generateStyledSheet = (mode: PlannerViewMode, title: string) => {
      const stats = getStatsForMode(mode);
      const data = hours.map(h => {
        const row: any = { Interval: `${h.toString().padStart(2, '0')}:00` };
        days.forEach((day, dow) => {
          const interval = forecast.find(i => i.dayOfWeek === dow && i.hour === h);
          let val = 0;
          if (mode === 'baseline') val = interval?.requiredAgents || 2;
          else if (mode === 'scheduled') val = interval?.scheduledAgents || 0;
          else val = interval?.capacity || 0;
          row[day] = val;
        });
        return row;
      });

      // Add Day Totals row to Excel data ONLY for Call Capacity mode
      if (mode === 'capacity') {
        const totalRow: any = { Interval: 'DAY TOTAL' };
        days.forEach((day, dow) => {
          totalRow[day] = forecast
            .filter(i => i.dayOfWeek === dow)
            .reduce((sum, i) => sum + (i.capacity || 0), 0);
        });
        data.push(totalRow);
      }

      const ws = XLSX.utils.json_to_sheet(data);
      XLSX.utils.book_append_sheet(workbook, ws, title);
    };

    generateStyledSheet('baseline', "Staffing Plan (Baseline)");
    generateStyledSheet('scheduled', "Staffing Plan (Capped)");
    generateStyledSheet('capacity', "Call Capacity");

    XLSX.writeFile(workbook, `Mawsool_Planning_Bundle_${new Date().toISOString().split('T')[0]}.xlsx`);
  };

  return (
    <div className="space-y-10 animate-in fade-in duration-500 pb-20">
      {/* HEADER CONTROLS */}
      <div className="bg-indigo-900/5 p-8 rounded-[3rem] border border-indigo-100 flex flex-col md:flex-row items-center justify-between gap-8">
        <div className="flex items-center gap-5">
           <div className="w-14 h-14 bg-indigo-600 rounded-[1.5rem] flex items-center justify-center text-white shadow-xl">
              <i className="fa-solid fa-file-import text-2xl"></i>
           </div>
           <div>
              <p className="text-[10px] font-black uppercase text-indigo-600 tracking-widest leading-none">Local Intelligence Engine</p>
              <h3 className="text-2xl font-black text-slate-900 uppercase mt-1 tracking-tight">Staffing Planner</h3>
           </div>
        </div>
        
        <div className="flex items-center gap-3">
          <label className="group cursor-pointer block">
            <div className="px-8 py-4 bg-white rounded-3xl border-2 border-dashed border-slate-200 hover:border-indigo-500 transition-all flex items-center gap-4 shadow-sm">
              <i className="fa-solid fa-cloud-arrow-up text-indigo-500 group-hover:animate-bounce"></i>
              <div className="text-left">
                <p className="text-[10px] font-black uppercase text-slate-900">Upload Data</p>
                <p className="text-[8px] text-slate-500 uppercase tracking-widest mt-0.5">14d Calls & AHT Tabs</p>
              </div>
              <input type="file" className="hidden" accept=".csv, .xlsx" onChange={handleFileUpload} />
            </div>
          </label>
          
          {forecast && (
            <button 
              onClick={exportToExcel}
              className="px-8 py-4 bg-emerald-600 text-white rounded-3xl shadow-lg hover:bg-emerald-500 active:scale-95 transition-all flex items-center gap-3"
            >
              <i className="fa-solid fa-file-excel"></i>
              <span className="text-[10px] font-black uppercase tracking-widest">Export Planning Bundle</span>
            </button>
          )}
        </div>
      </div>

      {/* CAPACITY & SCENARIO CONTROLS */}
      {forecast && !isProcessing && (
        <div className="bg-white border border-indigo-100 p-8 rounded-[3rem] shadow-sm animate-in slide-in-from-top-4 duration-500 space-y-6">
          <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-6">
            <div className="space-y-1">
              <h4 className="text-xs font-black uppercase tracking-widest text-indigo-600 flex items-center gap-2">
                <i className="fa-solid fa-sliders"></i> Scenario Planning
              </h4>
              <p className="text-[10px] text-slate-500 font-bold uppercase">Dynamic Heat Maps with Concurrent Agent Capping</p>
            </div>
            
            <div className="flex flex-wrap items-center gap-4">
              <div className="flex flex-col gap-1.5">
                <label className="text-[9px] font-black text-slate-400 uppercase ml-1">Max Concurrent Agents</label>
                <div className="relative">
                  <input 
                    type="number" 
                    min="1" max="200" 
                    value={maxConcurrentInput}
                    onChange={(e) => setMaxConcurrentInput(parseInt(e.target.value) || 1)}
                    className="w-24 px-5 py-3 bg-slate-50 border border-slate-200 rounded-2xl text-sm font-black text-indigo-700 outline-none focus:border-indigo-500 transition-colors"
                  />
                </div>
              </div>
              <button onClick={handleGenerateScenarios} className="mt-4 lg:mt-0 px-8 py-3.5 bg-indigo-600 text-white font-black text-[10px] uppercase tracking-widest rounded-2xl shadow-md hover:bg-indigo-500 active:scale-95 transition-all flex items-center gap-2">
                <i className="fa-solid fa-layer-group"></i> Apply Concurrent Cap
              </button>
            </div>
          </div>

          {scenariosGenerated && (
            <div className="flex flex-col md:flex-row items-center justify-between pt-6 border-t border-slate-50 gap-4">
              <div className="flex bg-slate-100 p-1 rounded-2xl">
                {(['baseline', 'scheduled', 'capacity'] as PlannerViewMode[]).map(mode => (
                  <button 
                    key={mode}
                    onClick={() => setViewMode(mode)}
                    className={`px-6 py-2.5 rounded-xl text-[9px] font-black uppercase tracking-widest transition-all ${viewMode === mode ? 'bg-indigo-600 text-white shadow-lg' : 'text-slate-500 hover:text-slate-700'}`}
                  >
                    {mode === 'baseline' ? 'Baseline Plan' : mode === 'scheduled' ? 'Capped Plan' : 'Call Capacity'}
                  </button>
                ))}
              </div>
              <div className="flex items-center gap-2">
                <div className="w-3 h-3 rounded-full bg-[#10b981]"></div><span className="text-[8px] font-black uppercase text-slate-400">Min</span>
                <div className="w-3 h-3 rounded-full bg-[#facc15]"></div><span className="text-[8px] font-black uppercase text-slate-400">Mid</span>
                <div className="w-3 h-3 rounded-full bg-[#ef4444]"></div><span className="text-[8px] font-black uppercase text-slate-400">Max</span>
              </div>
            </div>
          )}
        </div>
      )}

      {/* DATA TABLE */}
      {isProcessing ? (
        <div className="py-20 flex flex-col items-center gap-4">
          <div className="w-10 h-10 border-4 border-indigo-600 border-t-transparent rounded-full animate-spin"></div>
          <p className="text-[10px] font-black uppercase tracking-widest text-slate-500">Generating Scenario Intelligence...</p>
        </div>
      ) : forecast ? (
        <div className="space-y-10">
          <div className="space-y-4">
            <div className="flex items-center justify-between px-4">
              <h5 className="text-[11px] font-black uppercase text-indigo-700 tracking-widest border-l-4 border-indigo-600 pl-3">
                {viewMode === 'baseline' ? 'Baseline Hourly Roster' : viewMode === 'scheduled' ? 'Staffing Roster (Capped)' : 'Resultant Hourly Call Capacity'}
              </h5>
              <p className="text-[9px] font-black text-slate-400 uppercase tracking-tighter italic">Heat map values scaled per interval trend</p>
            </div>
            <div className="overflow-x-auto custom-scrollbar rounded-[3rem] border border-slate-100 shadow-xl bg-white">
              <table className="w-full border-collapse text-left min-w-[900px]">
                <thead>
                  <tr className="bg-slate-50">
                    <th className="p-6 border-b border-r border-slate-100 text-[10px] font-black uppercase text-slate-400 tracking-[0.2em] sticky left-0 z-20 bg-inherit">Interval</th>
                    {days.map((day, i) => (
                      <th key={i} className="p-6 border-b border-slate-100 text-center text-[10px] font-black uppercase text-indigo-600 tracking-widest">{day}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {hours.map((h, hIdx) => {
                    const displayHour = `${h.toString().padStart(2, '0')}:00 - ${(h === 23 ? 0 : h + 1).toString().padStart(2, '0')}:00`;
                    return (
                      <tr key={hIdx}>
                        <td className="p-4 border-b border-r border-slate-100 font-black text-[10px] text-slate-500 uppercase tracking-widest sticky left-0 z-10 bg-white">
                          {displayHour}
                        </td>
                        {days.map((_, dow) => {
                          const interval = forecast.find(i => i.dayOfWeek === dow && i.hour === h);
                          let displayValue = 0;
                          if (viewMode === 'baseline') displayValue = interval?.requiredAgents || 2;
                          else if (viewMode === 'scheduled') displayValue = interval?.scheduledAgents || 0;
                          else displayValue = interval?.capacity || 0;
                          
                          const bgColor = getHeatMapColor(displayValue, currentStats.min, currentStats.max);
                          return (
                            <td key={dow} style={{ backgroundColor: bgColor }} className="p-4 border-b border-r border-slate-100/30 text-center transition-all duration-300">
                              <span className="text-sm font-black text-black/80">{displayValue}</span>
                            </td>
                          );
                        })}
                      </tr>
                    );
                  })}
                  {/* DAY TOTAL ROW - Only visible for Call Capacity */}
                  {viewMode === 'capacity' && (
                    <tr className="bg-slate-900 text-white font-black">
                      <td className="p-6 text-[10px] uppercase tracking-widest sticky left-0 z-10 bg-slate-900 border-r border-slate-800">Day Total</td>
                      {dayTotals.map((total, idx) => (
                        <td key={idx} className="p-6 text-center text-sm border-r border-slate-800">
                          {Math.round(total).toLocaleString()}
                        </td>
                      ))}
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      ) : (
        <div className="py-20 text-center space-y-4 bg-slate-50 rounded-[3rem] border border-slate-100">
           <i className="fa-solid fa-clock-rotate-left text-5xl text-slate-200"></i>
           <p className="text-sm font-bold text-slate-400 uppercase tracking-widest">Process history to view hourly plans and capacity</p>
        </div>
      )}

      {/* FOOTER LEGEND */}
      <div className="bg-slate-50 p-10 rounded-[3rem] border border-slate-100 space-y-6">
        <h4 className="text-[10px] font-black uppercase text-slate-500 tracking-[0.2em] flex items-center gap-2">
          <i className="fa-solid fa-circle-info text-indigo-500"></i> Planning Assumptions
        </h4>
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-8">
          <div className="space-y-1">
            <p className="text-[8px] font-black text-slate-400 uppercase">Workload Model</p>
            <p className="text-xs font-bold text-slate-700">75% Fixed Utilization</p>
          </div>
          <div className="space-y-1">
            <p className="text-[8px] font-black text-slate-400 uppercase">Shrinkage Factor</p>
            <p className="text-xs font-bold text-slate-700">12.5% Availability Buffer</p>
          </div>
          <div className="space-y-1">
            <p className="text-[8px] font-black text-slate-400 uppercase">Operating Hours</p>
            <p className="text-xs font-bold text-slate-700">09:00 - 03:00 (Baghdad Sync)</p>
          </div>
          <div className="space-y-1">
            <p className="text-[8px] font-black text-slate-400 uppercase">Logic Engine</p>
            <p className="text-xs font-bold text-slate-700">Linear Demand Redistribution</p>
          </div>
        </div>
      </div>
    </div>
  );
};

export default PlannerTab;
