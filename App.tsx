
import React, { useState, useEffect, useRef, useTransition } from 'react';
import { ShieldCheck, ArrowLeft, HardDrive, Wifi, RefreshCw, Save, Zap, Gauge } from 'lucide-react';
import { DropZone } from './components/DropZone';
import { ResultTable } from './components/ResultTable';
import { DashboardStats } from './components/DashboardStats';
import { StatusBubble } from './components/StatusBubble';
import { HistorySidebar } from './components/HistorySidebar';
import { parseFile, normalizeData, parseOpayoData, parsePenairData } from './utils/excel';
import { findAnomalies, crossReferenceOpayo, crossReferencePenair } from './utils/comparator';
import { saveReport, getSavedReports, deleteReport, renameReport, clearAllReports, restoreBackup, checkBackupExists, mergeExternalHistory, getCloudConfig } from './services/storageService';
import { fetchDriveFile, getDriveConfig, saveDriveConfig } from './services/googleDriveService';
import { DisputeRecord, SavedReport } from './types';

function App() {
  const [baseFile, setBaseFile] = useState<File | null>(null);
  const [newFile, setNewFile] = useState<File | null>(null);
  const [opayoFile, setOpayoFile] = useState<File | null>(null); 
  const [penairFile, setPenairFile] = useState<File | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [isSyncingDrive, setIsSyncingDrive] = useState(false);
  const [syncError, setSyncError] = useState<string | null>(null);
  const [anomalies, setAnomalies] = useState<DisputeRecord[]>([]);
  const [hasCompared, setHasCompared] = useState(false);
  const [showNoChange, setShowNoChange] = useState(false);
  const [isSidebarOpen, setIsSidebarOpen] = useState(false);
  const [savedReports, setSavedReports] = useState<SavedReport[]>([]);
  const [currentReportId, setCurrentReportId] = useState<string | null>(null);
  const [backupAvailable, setBackupAvailable] = useState(false);
  const [isCloudSync, setIsCloudSync] = useState(false);
  const [isPending, startTransition] = useTransition();

  const performAnalysis = async (master: File, batch: File, opayo: File | null, penair: File | null) => {
    setIsProcessing(true);
    
    // Ensure the browser renders the loader before thread-blocking starts
    requestAnimationFrame(async () => {
      try {
        const [baseRaw, newRaw, opayoRaw, penairRaw] = await Promise.all([
          parseFile(master),
          parseFile(batch),
          opayo ? parseFile(opayo) : Promise.resolve([]),
          penair ? parseFile(penair) : Promise.resolve([])
        ]);

        const baseRecords = normalizeData(baseRaw);
        const newRecords = normalizeData(newRaw);
        let foundAnomalies = findAnomalies(baseRecords, newRecords);

        if (opayoRaw.length > 0) {
          const opayoData = parseOpayoData(opayoRaw);
          foundAnomalies = crossReferenceOpayo(foundAnomalies, opayoData);
          if (penairRaw.length > 0) {
            const penairData = parsePenairData(penairRaw);
            foundAnomalies = crossReferencePenair(foundAnomalies, penairData);
          }
        }

        startTransition(() => {
          setAnomalies(foundAnomalies);
          setHasCompared(true);
          setCurrentReportId(null);
          if (foundAnomalies.length === 0) setShowNoChange(true);
        });

        if (foundAnomalies.length > 0) {
          const timestamp = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
          saveReport(`Turbo: ${batch.name} (${timestamp})`, master.name, batch.name, foundAnomalies, null).then(() => loadHistory());
        }
      } catch (error) {
        console.error("Turbo Analysis Stalled:", error);
      } finally {
        setIsProcessing(false);
      }
    });
  };

  const syncDriveSources = async (force: boolean = false) => {
    const config = getDriveConfig();
    const hasAnyConfig = config.opayoBridgeUrl || config.batchBridgeUrl || config.baseFileId;
    if (!hasAnyConfig) return;

    if (force) setIsSyncingDrive(true);
    setSyncError(null);
    
    try {
      const [opayoRes, batchRes, masterRes] = await Promise.all([
        config.opayoBridgeUrl ? fetchDriveFile(config.opayoBridgeUrl, 'Opayo_Latest.xlsx') : Promise.resolve(null),
        config.batchBridgeUrl ? fetchDriveFile(config.batchBridgeUrl, 'Chargebacks_Latest.xlsx') : Promise.resolve(null),
        config.baseFileId ? fetchDriveFile(config.baseFileId, 'Master_DB_Latest.xlsx') : Promise.resolve(null)
      ]);

      if (opayoRes) setOpayoFile(opayoRes.file);
      if (masterRes) setBaseFile(masterRes.file);
      if (batchRes) setNewFile(batchRes.file);
    } catch (err: any) {
      setSyncError("Cloud connection pending...");
    } finally {
      setIsSyncingDrive(false);
    }
  };

  const loadHistory = async () => {
    const reports = await getSavedReports();
    setSavedReports(reports);
    setBackupAvailable(checkBackupExists());
    const config = getCloudConfig();
    setIsCloudSync(!!(config && config.enabled));
  };

  useEffect(() => {
    loadHistory();
    syncDriveSources(true);
  }, []);

  const handleReset = () => {
    setNewFile(null);
    setAnomalies([]);
    setHasCompared(false);
    setShowNoChange(false);
    setCurrentReportId(null);
  };

  const driveConfig = getDriveConfig();

  return (
    <div className="flex min-h-screen bg-transparent font-sans overflow-hidden">
      <HistorySidebar 
        isOpen={isSidebarOpen}
        toggleSidebar={() => setIsSidebarOpen(!isSidebarOpen)}
        reports={savedReports}
        currentReportId={currentReportId}
        onLoad={(report) => { startTransition(() => { setAnomalies(report.anomalies); setHasCompared(true); setCurrentReportId(report.id); setIsSidebarOpen(false); }); }}
        onDelete={async (id) => { await deleteReport(id); loadHistory(); }}
        onRename={async (id, name) => { await renameReport(id, name); loadHistory(); }}
        onClearAll={async () => { await clearAllReports(); loadHistory(); }}
        canRestore={backupAvailable}
        onRestore={async () => { await restoreBackup(); loadHistory(); }}
        onImport={async (file) => {
          try {
            const text = await file.text();
            mergeExternalHistory(text);
            await loadHistory();
          } catch (err) { alert("Failed to import."); }
        }}
        onTriggerDriveSync={() => syncDriveSources(true)}
        syncError={syncError}
      />

      <div className="flex-1 flex flex-col min-w-0 h-screen overflow-y-auto ml-20 transition-all duration-300">
        <header className="glass-panel border-b border-white/20 sticky top-0 z-30 shadow-sm shrink-0">
          <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-20 flex items-center justify-between">
            <div className="flex items-center gap-4">
              <div className="bg-gradient-to-br from-indigo-500 to-violet-600 p-2.5 rounded-xl shadow-lg cursor-pointer" onClick={handleReset}>
                <ShieldCheck className="text-white h-6 w-6" />
              </div>
              <div>
                <h1 className="text-xl font-black text-slate-900 tracking-tight cursor-pointer" onClick={handleReset}>
                  Dispute Delta <span className="text-indigo-600">Portal</span>
                </h1>
                <div className="flex items-center gap-2 mt-0.5">
                   <p className="text-[10px] text-slate-400 font-bold uppercase tracking-widest">Engine:</p>
                   <span className="text-[10px] text-indigo-600 font-extrabold uppercase bg-indigo-50 px-1.5 py-0.5 rounded border border-indigo-100 flex items-center gap-1">
                      <Gauge size={10} /> Turbo (Sub-5s)
                   </span>
                   {driveConfig.autoProcess && (
                     <span className="text-[10px] text-emerald-600 font-extrabold uppercase bg-emerald-50 px-1.5 py-0.5 rounded border border-emerald-100 flex items-center gap-1 animate-pulse">
                        <Zap size={10} /> Autopilot
                     </span>
                   )}
                </div>
              </div>
            </div>

            <div className="flex items-center gap-3">
               {isSyncingDrive && (
                 <div className="flex items-center gap-2 bg-indigo-50 text-indigo-700 px-3 py-1.5 rounded-lg text-xs font-bold animate-pulse border border-indigo-100">
                   <RefreshCw size={14} className="animate-spin" /> Live Syncing...
                 </div>
               )}
               <div className={`flex items-center gap-2 px-3 py-1.5 rounded-xl border text-[11px] font-bold uppercase tracking-wide transition-colors ${isCloudSync ? 'bg-emerald-50 text-emerald-700 border-emerald-100' : 'bg-slate-100 text-slate-400 border-slate-200'}`}>
                 {isCloudSync ? <Wifi size={14} /> : <HardDrive size={14} />}
                 <span>{isCloudSync ? 'Cloud Database' : 'Local Archive'}</span>
               </div>
            </div>
          </div>
        </header>

        <main className="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-6 lg:px-8 py-10 space-y-8">
          {!hasCompared && !currentReportId && (
            <div className="glass-panel rounded-3xl shadow-xl border border-white/50 p-6 sm:p-10 transition-all duration-500 relative overflow-hidden animate-bounce-in">
              <div className="grid grid-cols-1 md:grid-cols-2 gap-8 relative mb-10">
                <DropZone label="Master Database" file={baseFile} onFileSelect={setBaseFile} onClear={() => setBaseFile(null)} disabled={isProcessing} isDriveSynced={!!driveConfig.baseFileId} isSyncing={isSyncingDrive} />
                <DropZone label="Incoming Batch" file={newFile} onFileSelect={setNewFile} onClear={() => setNewFile(null)} disabled={isProcessing} isDriveSynced={!!driveConfig.batchBridgeUrl} isSyncing={isSyncingDrive} onOpenSettings={() => setIsSidebarOpen(true)} />
              </div>

              <div className="pt-8 border-t border-slate-100 grid grid-cols-1 md:grid-cols-2 gap-6">
                <DropZone label="Opayo Context (High Speed)" file={opayoFile} onFileSelect={setOpayoFile} onClear={() => setOpayoFile(null)} disabled={isProcessing} isSecondary isDriveSynced={!!driveConfig.opayoBridgeUrl} isSyncing={isSyncingDrive} onOpenSettings={() => setIsSidebarOpen(true)} />
                <DropZone label="Travel Context" file={penairFile} onFileSelect={setPenairFile} onClear={() => setPenairFile(null)} disabled={isProcessing} isSecondary />
              </div>

              <div className="mt-12 flex justify-center">
                <button
                  onClick={() => performAnalysis(baseFile!, newFile!, opayoFile, penairFile)}
                  disabled={!baseFile || !newFile || isProcessing}
                  className={`group px-12 py-5 rounded-3xl font-black text-white transition-all flex items-center gap-4 text-xl shadow-2xl ${!baseFile || !newFile || isProcessing ? 'bg-slate-300' : 'bg-gradient-to-r from-indigo-600 to-violet-600 hover:scale-[1.02]'}`}
                >
                  {isProcessing ? <><RefreshCw className="animate-spin" /> Identifying Deltas...</> : <><ShieldCheck size={28} /> Start Turbo Analysis</>}
                </button>
              </div>
            </div>
          )}

          {(hasCompared || currentReportId) && (
             <div className="animate-fade-in space-y-10 pb-20">
               <div className="flex items-center justify-between bg-white/80 backdrop-blur-md p-4 rounded-3xl border border-white shadow-lg sticky top-24 z-20">
                  <div className="flex items-center gap-3">
                    <button onClick={handleReset} className="p-3 hover:bg-slate-100 rounded-2xl transition-colors text-slate-500">
                      <ArrowLeft size={20} />
                    </button>
                    <span className="text-sm font-black text-slate-900 uppercase tracking-widest">Analysis Active</span>
                  </div>
                  {!currentReportId && hasCompared && (
                    <button onClick={() => { setBaseFile(newFile); handleReset(); }} className="flex items-center gap-2 px-6 py-3 bg-emerald-600 text-white rounded-2xl text-[10px] font-black uppercase tracking-widest hover:bg-emerald-700 shadow-xl shadow-emerald-100 transition-all">
                      <Save size={16} /> Sync to Master
                    </button>
                  )}
               </div>
               <DashboardStats data={anomalies} />
               <ResultTable data={anomalies} />
             </div>
          )}
        </main>
      </div>
      <StatusBubble show={showNoChange} onDismiss={() => setShowNoChange(false)} />
    </div>
  );
}

export default App;
