
import React, { useState, useMemo } from 'react';
import { DisputeRecord } from '../types';
import { AlertTriangle, Download, ArrowUp, ArrowDown, ListFilter, ShieldCheck } from 'lucide-react';

declare const XLSX: any;

interface ResultTableProps {
  data: DisputeRecord[];
  onCaseRefClick?: (record: DisputeRecord) => void;
}

export const ResultTable: React.FC<ResultTableProps> = ({ data, onCaseRefClick }) => {
  const [sortConfig, setSortConfig] = useState<{ key: keyof DisputeRecord; direction: 'asc' | 'desc' } | null>(null);
  const [displayLimit, setDisplayLimit] = useState(200);

  const isHistoryView = data.length > 0 && 'importDate' in data[0];

  const sortedData = useMemo(() => {
    if (!sortConfig) return data;
    return [...data].sort((a, b) => {
      const aVal = a[sortConfig.key];
      const bVal = b[sortConfig.key];
      if (sortConfig.key === 'transactionAmount' || sortConfig.key === 'disputeAmount') {
        return sortConfig.direction === 'asc' ? Number(aVal) - Number(bVal) : Number(bVal) - Number(aVal);
      }
      return sortConfig.direction === 'asc' ? String(aVal).localeCompare(String(bVal)) : String(bVal).localeCompare(String(aVal));
    });
  }, [data, sortConfig]);

  const displayedData = useMemo(() => sortedData.slice(0, displayLimit), [sortedData, displayLimit]);

  if (!data || data.length === 0) return null;

  const handleDownloadExcel = () => {
    if (typeof XLSX === 'undefined') return;
    const ws = XLSX.utils.json_to_sheet(sortedData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Anomalies");
    XLSX.writeFile(wb, `Dispute_Deltas_${data.length}.xlsx`);
  };

  const renderHeader = (label: string, key: keyof DisputeRecord, align: 'left' | 'right' = 'left') => (
    <th 
      className={`px-6 py-4 text-${align} text-[10px] font-black text-slate-400 uppercase tracking-widest cursor-pointer hover:bg-slate-50 sticky top-0 z-20 bg-white border-b border-slate-100`}
      onClick={() => setSortConfig({ key, direction: sortConfig?.key === key && sortConfig.direction === 'asc' ? 'desc' : 'asc' })}
    >
      <div className={`flex items-center gap-1.5 ${align === 'right' ? 'justify-end' : ''}`}>
        {label}
        {sortConfig?.key === key && (sortConfig.direction === 'asc' ? <ArrowUp size={10} /> : <ArrowDown size={10} />)}
      </div>
    </th>
  );

  return (
    <div className="bg-white rounded-3xl shadow-2xl border border-slate-100 overflow-hidden flex flex-col">
      <div className="p-6 border-b border-slate-50 flex items-center justify-between bg-white shrink-0">
        <div className="flex items-center gap-4">
          <div className="bg-indigo-600 p-3 rounded-2xl text-white shadow-lg"><ShieldCheck size={24} /></div>
          <div>
            <h2 className="text-xl font-black text-slate-900">Analysis Intelligence</h2>
            <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">
              Showing {displayedData.length} of {data.length.toLocaleString()} Records
            </p>
          </div>
        </div>
        <button onClick={handleDownloadExcel} className="flex items-center gap-2 px-6 py-3 rounded-xl text-xs font-black uppercase tracking-widest bg-indigo-50 text-indigo-600 hover:bg-indigo-100 transition-all">
          <Download size={16} /> Export Dataset
        </button>
      </div>

      <div className="overflow-x-auto max-h-[70vh]">
        <table className="min-w-full divide-y divide-slate-100">
          <thead>
            <tr>
              {renderHeader('Merchant', 'merchant')}
              {renderHeader('Reference', 'caseReference')}
              {renderHeader('Amount', 'transactionAmount', 'right')}
              {renderHeader('Date', 'transactionDate')}
              {renderHeader('Opayo', 'opayoMatch', 'right')}
              {renderHeader('Folder', 'folderNumber')}
            </tr>
          </thead>
          <tbody className="bg-white divide-y divide-slate-50">
            {displayedData.map((row, idx) => (
              <tr key={idx} className="hover:bg-indigo-50/30 transition-colors">
                <td className="px-6 py-4 text-xs font-black text-slate-900 truncate max-w-[150px]">{row.merchant}</td>
                <td className="px-6 py-4 text-xs font-bold text-indigo-600 font-mono" onClick={() => onCaseRefClick?.(row)}>{row.caseReference}</td>
                <td className="px-6 py-4 text-sm text-right font-black text-slate-900">
                  {Number(row.transactionAmount).toLocaleString('en-GB', { style: 'currency', currency: 'GBP' })}
                </td>
                <td className="px-6 py-4 text-xs font-bold text-slate-400">{row.transactionDate}</td>
                <td className="px-6 py-4 text-right">
                  {row.opayoMatch === 'MATCH' ? (
                    <span className="px-3 py-1 rounded-full text-[9px] font-black uppercase bg-emerald-50 text-emerald-600 border border-emerald-100">Verified</span>
                  ) : (
                    <span className="px-3 py-1 rounded-full text-[9px] font-black uppercase bg-amber-50 text-amber-600 border border-amber-100">Pending</span>
                  )}
                </td>
                <td className="px-6 py-4 text-xs font-bold text-slate-400 font-mono">{row.folderNumber || '-'}</td>
              </tr>
            ))}
          </tbody>
        </table>
        {data.length > displayLimit && (
          <div className="p-8 flex justify-center bg-slate-50/50">
             <button 
               onClick={() => setDisplayLimit(prev => prev + 1000)}
               className="px-8 py-3 bg-indigo-600 text-white rounded-2xl font-black text-xs uppercase tracking-widest hover:bg-indigo-700 shadow-xl transition-all"
             >
               Load More Results
             </button>
          </div>
        )}
      </div>
    </div>
  );
};
