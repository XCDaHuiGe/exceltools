import React, { useState, useRef, useCallback, useEffect } from "react";
import { motion, AnimatePresence } from "motion/react";
import {
  CloudUpload,
  FileSpreadsheet,
  X,
  Sparkles,
  Layers,
  Split,
  ChevronDown,
  Info
} from "lucide-react";
import * as XLSX from "xlsx";
import JSZip from "jszip";
import { saveAs } from "file-saver";
import { cn } from "@/src/lib/utils";

function useDebounce<T>(value: T, delay: number): T {
  const [debouncedValue, setDebouncedValue] = useState<T>(value);
  useEffect(() => {
    const handler = setTimeout(() => setDebouncedValue(value), delay);
    return () => clearTimeout(handler);
  }, [value, delay]);
  return debouncedValue;
}

// --- Types ---
type Tab = "merge" | "split";

interface MergeFile {
  file: File;
  id: string;
}

interface SplitConfig {
  sheetName: string;
  startRow: number;
  columnIdx: number;
}

// --- Components ---

const Header = ({ activeTab, onTabChange }: { activeTab: Tab; onTabChange: (t: Tab) => void }) => (
  <header className="flex justify-between items-start mb-8">
    <div>
      <div className="flex items-center gap-3 mb-1">
        <div className="w-3 h-3 bg-emerald-400 rounded-full animate-pulse shadow-[0_0_10px_rgba(52,211,153,0.8)]"></div>
        <h1 className="text-2xl brand-gradient-text uppercase">Excel 极速办公</h1>
        <span className="px-2 py-0.5 text-[10px] font-bold border border-emerald-500/30 text-emerald-400 rounded bg-emerald-500/10 tracking-widest uppercase">V2.0 专业版</span>
      </div>
      <p className="text-xs text-slate-400 uppercase tracking-widest font-medium">高效 Excel 批处理引擎</p>
      <p className="text-[10px] text-slate-600 tracking-wider">设计者: <span className="text-blue-400/70">XC_gaigai</span> <span className="text-slate-500">by</span> <span className="text-emerald-400/60">vibecoding</span></p>
    </div>
    <div className="flex gap-4">
      <div className="text-right">
        <div className="text-[10px] text-slate-500 uppercase tracking-widest mb-1">运行状态</div>
        <div className="text-sm font-mono text-emerald-400">稳定 // 低延迟</div>
      </div>
    </div>
  </header>
);

const StatusBar = ({ progress, statusMsg }: { progress: number; statusMsg: string }) => (
  <div className="col-span-2">
    <div className="flex justify-between items-end mb-2">
      <div className="text-[10px] font-bold text-blue-400 uppercase tracking-widest italic">
        {statusMsg ? `当前任务: ${statusMsg}` : "任务处理进程 #01"}
      </div>
      <div className="text-xs font-mono text-slate-400">{Math.round(progress)}% 已完成</div>
    </div>
    <div className="h-1.5 w-full bg-slate-950 rounded-full overflow-hidden border border-white/5">
      <motion.div 
        className="h-full bg-gradient-to-r from-blue-600 to-emerald-400 shadow-[0_0_15px_rgba(59,130,246,0.5)]"
        initial={{ width: 0 }}
        animate={{ width: `${progress}%` }}
        transition={{ type: "spring", bounce: 0, duration: 0.5 }}
      />
    </div>
    <div className="mt-2 flex justify-between">
      <span className="text-[10px] text-slate-600 uppercase font-bold tracking-tighter">任务类型: 自动化多表数据聚合</span>
      <span className="text-[10px] text-slate-600 font-mono">预估时长: 0.4s</span>
    </div>
  </div>
);

export default function App() {
  const [activeTab, setActiveTab] = useState<Tab>("merge");
  const [progress, setProgress] = useState(0);
  const [statusMsg, setStatusMsg] = useState("");
  
  // Merge state
  const [mergeFiles, setMergeFiles] = useState<MergeFile[]>([]);
  const [outputFormat, setOutputFormat] = useState<'csv' | 'xlsx'>('csv');
  
  // Split state
  const [splitFile, setSplitFile] = useState<File | null>(null);
  const [splitWb, setSplitWb] = useState<XLSX.WorkBook | null>(null);
  const [splitConfigInput, setSplitConfigInput] = useState<SplitConfig>({
    sheetName: "",
    startRow: 1,
    columnIdx: 0
  });
  const [splitConfig, setSplitConfig] = useState<SplitConfig>({
    sheetName: "",
    startRow: 1,
    columnIdx: 0
  });
  const debouncedStartRow = useDebounce(splitConfigInput.startRow, 150);
  useEffect(() => {
    setSplitConfig(prev => ({ ...prev, startRow: debouncedStartRow }));
  }, [debouncedStartRow]);

  const updateStatus = (percent: number, msg: string) => {
    setProgress(percent);
    setStatusMsg(msg);
  };

  // --- Merge Handlers ---
  const handleMergeFiles = (files: FileList | null) => {
    if (!files) return;
    const newFiles = Array.from(files).map(f => ({
      file: f,
      id: Math.random().toString(36).substring(7)
    }));
    setMergeFiles(prev => [...prev, ...newFiles]);
  };

  const removeMergeFile = (id: string) => {
    setMergeFiles(prev => prev.filter(f => f.id !== id));
  };

  const executeMerge = async () => {
    if (mergeFiles.length === 0) return;

    try {
      updateStatus(5, "初始化解析引擎...");
      const allData: any[][] = [];
      let headers: any[] | null = null;
      const totalFiles = mergeFiles.length;

      for (let i = 0; i < mergeFiles.length; i++) {
        const item = mergeFiles[i];

        try {
          updateStatus(5 + (i / totalFiles) * 80, `正在解析: ${item.file.name}`);

          const buf = await item.file.arrayBuffer();
          const wb = XLSX.read(buf, { type: 'array', cellDates: true });
          const firstSheetName = wb.SheetNames[0];
          const rows = XLSX.utils.sheet_to_json(wb.Sheets[firstSheetName], { header: 1 }) as any[][];

          if (rows.length > 0) {
            if (!headers) {
              headers = [...rows[0], "文件名"];
            }
            const fileName = item.file.name.replace(/\.[^/.]+$/, ""); // 移除扩展名
            rows.slice(1).forEach(row => {
              allData.push([...row, fileName]);
            });
          }
        } catch (fileErr) {
          console.error(`文件 ${item.file.name} 处理失败:`, fileErr);
        }

        await new Promise(resolve => setTimeout(resolve, 0));
      }

      updateStatus(88, "生成最终结果...");

      const headerRow = headers ? [headers] : [];
      const allDataWithHeader = headerRow.concat(allData);
      
      let blobResult: Blob;
      let fileName: string;
      
      if (outputFormat === 'xlsx') {
        // Excel格式：保留完整数据类型和精度
        const ws = XLSX.utils.aoa_to_sheet(allDataWithHeader, { cellDates: true });
        const newWb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(newWb, ws, "合并结果");
        const wbout = XLSX.write(newWb, { bookType: 'xlsx', type: 'array' });
        blobResult = new Blob([wbout], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
        fileName = `Excel_合并结果_${Date.now()}.xlsx`;
      } else {
        // CSV格式：处理速度快，适合大数据量
        const ws = XLSX.utils.aoa_to_sheet(allDataWithHeader);
        const csv = XLSX.utils.sheet_to_csv(ws);
        blobResult = new Blob(["\ufeff" + csv], { type: "text/csv;charset=utf-8;" });
        fileName = `Excel_合并结果_${Date.now()}.csv`;
      }
      saveAs(blobResult, fileName);

      updateStatus(100, "合并已完成");
      setTimeout(() => updateStatus(0, ""), 3000);
    } catch (err) {
      console.error(err);
      updateStatus(0, "引擎故障: 处理中断");
    }
  };

  // --- Split Handlers ---
  const handleSplitFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    updateStatus(50, "载入工作簿...");
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    const firstSheet = wb.SheetNames[0];
    setSplitFile(file);
    setSplitWb(wb);
    setSplitConfig({ sheetName: firstSheet, startRow: 1, columnIdx: 0 });
    setSplitConfigInput({ sheetName: firstSheet, startRow: 1, columnIdx: 0 });
    updateStatus(100, "分析完成");
    setTimeout(() => updateStatus(0, ""), 2000);
  };

  const executeSplit = async () => {
    if (!splitWb || !splitConfig.sheetName) return;

    try {
      updateStatus(5, "启动拆分引擎...");
      const ws = splitWb.Sheets[splitConfig.sheetName];
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1 }) as any[][];

      const startIdx = splitConfig.startRow;
      const header = rows.slice(0, startIdx);
      const dataRows = rows.slice(startIdx);
      const groups: Record<string, any[][]> = {};

      dataRows.forEach(row => {
        const val = row[splitConfig.columnIdx] === undefined || row[splitConfig.columnIdx] === ""
          ? "未分类"
          : String(row[splitConfig.columnIdx]).replace(/[\\/:*?"<>|]/g, "_");

        if (!groups[val]) {
          groups[val] = header.map(h => h);
        }
        groups[val].push(row);
      });

      const zip = new JSZip();
      const keys = Object.keys(groups);
      const totalKeys = keys.length;

      for (let i = 0; i < keys.length; i++) {
        const key = keys[i];
        updateStatus(5 + (i / totalKeys) * 85, `正在打包: ${key}`);

        const tempWs = XLSX.utils.aoa_to_sheet(groups[key]);
        const tempWb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(tempWb, tempWs, "拆分详情");

        const wbout = XLSX.write(tempWb, { bookType: 'xlsx', type: 'array' });
        zip.file(`${key}.xlsx`, wbout);

        if (i % 10 === 0) {
          await new Promise(resolve => setTimeout(resolve, 0));
        }
      }

      updateStatus(92, "生成压缩包...");
      const content = await zip.generateAsync({ type: "blob" });
      saveAs(content, `Excel_拆分结果_${Date.now()}.zip`);

      updateStatus(100, "拆分已完成");
      setTimeout(() => updateStatus(0, ""), 3000);
    } catch (err) {
      console.error(err);
      updateStatus(0, "拆分故障: 检查配置");
    }
  };

  return (
    <div className="fixed inset-0 bg-brand-bg overflow-hidden flex items-center justify-center font-sans text-slate-200">
      {/* Atmospheric Background Elements */}
      <div className="absolute top-0 left-1/4 w-96 h-96 bg-blue-600/10 rounded-full blur-[120px]" />
      <div className="absolute bottom-0 right-1/4 w-96 h-96 bg-emerald-600/10 rounded-full blur-[120px]" />

      {/* Main Application Interface */}
      <motion.div 
        className="relative w-[1100px] h-[720px] max-w-[95vw] max-h-[90vh] glass-panel p-8 flex flex-col overflow-hidden"
        initial={{ opacity: 0, scale: 0.95 }}
        animate={{ opacity: 1, scale: 1 }}
        transition={{ duration: 0.8, ease: "easeOut" }}
      >
        <Header activeTab={activeTab} onTabChange={setActiveTab} />

        {/* Navigation Tabs */}
        <div className="flex p-1 bg-slate-950/50 rounded-xl border border-white/5 mb-6 w-fit mx-auto">
          <button 
            onClick={() => setActiveTab("merge")}
            className={cn(
              "px-8 py-2.5 rounded-lg text-sm font-bold flex items-center gap-2 transition-all",
              activeTab === "merge" ? "bg-blue-600 text-white shadow-lg shadow-blue-600/20" : "text-slate-400 hover:text-white"
            )}
          >
            <Layers className="w-4 h-4" />
            极速合并
          </button>
          <button 
            onClick={() => setActiveTab("split")}
            className={cn(
              "px-8 py-2.5 rounded-lg text-sm font-bold flex items-center gap-2 transition-all",
              activeTab === "split" ? "bg-blue-600 text-white shadow-lg shadow-blue-600/20" : "text-slate-400 hover:text-white"
            )}
          >
            <Split className="w-4 h-4" />
            智能拆分
          </button>
        </div>

        {/* Interaction Area */}
        <div className="flex-1 flex flex-col gap-6 overflow-hidden">
          <AnimatePresence mode="wait">
            {activeTab === "merge" ? (
              <motion.div 
                key="merge"
                initial={{ opacity: 0, scale: 0.98 }}
                animate={{ opacity: 1, scale: 1 }}
                exit={{ opacity: 0, scale: 0.98 }}
                className="flex-1 flex flex-col gap-5 overflow-hidden"
              >
                {/* Compact Upload Section */}
                <div className="flex items-center justify-between p-4 bg-slate-950/40 border border-white/5 rounded-2xl shrink-0">
                  <div className="flex items-center gap-4">
                    <div className="p-2.5 bg-blue-500/10 rounded-xl text-blue-400 ring-1 ring-blue-500/20">
                      <Layers className="w-5 h-5" />
                    </div>
                    <div>
                      <h3 className="text-sm font-bold text-slate-200">待合并队列</h3>
                      <p className="text-[10px] text-slate-500 uppercase tracking-widest font-mono">
                        {mergeFiles.length} FILES LOADED // READY FOR BATCH
                      </p>
                    </div>
                  </div>
                  
                  <label className="flex items-center gap-2 px-5 py-2.5 bg-blue-600/10 hover:bg-blue-600/20 border border-blue-500/20 rounded-xl text-blue-400 text-xs font-black tracking-widest transition-all cursor-pointer group">
                    <input 
                      type="file" 
                      multiple 
                      accept=".xlsx,.xls,.csv" 
                      className="hidden" 
                      onChange={(e) => handleMergeFiles(e.target.files)}
                    />
                    <CloudUpload className="w-4 h-4 group-hover:scale-110 transition-transform" />
                    添加数据集
                  </label>
                </div>

                {/* Wide Scrollable File List */}
                <div className="flex-1 bg-slate-950/20 border border-white/5 rounded-2xl overflow-hidden flex flex-col p-4">
                  <div className="flex-1 overflow-y-auto custom-scrollbar pr-2">
                    {mergeFiles.length === 0 ? (
                      <div className="h-full flex flex-col items-center justify-center text-center opacity-30">
                        <FileSpreadsheet className="w-12 h-12 mb-4" />
                        <p className="text-sm font-mono uppercase tracking-widest">Awaiting Data Streams</p>
                        <p className="text-[10px] mt-1 italic">上传文件以开始合并任务</p>
                      </div>
                    ) : (
                      <div className="grid grid-cols-4 gap-3">
                        <AnimatePresence mode="popLayout">
                          {mergeFiles.map((f) => (
                            <motion.div 
                              key={f.id}
                              initial={{ opacity: 0, y: 10 }}
                              animate={{ opacity: 1, y: 0 }}
                              exit={{ opacity: 0, scale: 0.9 }}
                              className="group flex items-center justify-between p-3 bg-white/5 border border-white/10 rounded-xl hover:bg-white/10 hover:border-white/20 transition-all"
                            >
                              <div className="flex items-center gap-3 min-w-0">
                                <div className="p-1.5 bg-slate-900 rounded-lg text-blue-400/60 shrink-0">
                                  <FileSpreadsheet className="w-3.5 h-3.5" />
                                </div>
                                <span className="text-[11px] font-mono text-slate-300 truncate tracking-tighter">
                                  {f.file.name}
                                </span>
                              </div>
                              <button 
                                onClick={() => removeMergeFile(f.id)}
                                className="p-1 text-slate-500 hover:text-red-400 hover:bg-red-400/10 rounded-md transition-all shrink-0 ml-2"
                              >
                                <X className="w-3.5 h-3.5" />
                              </button>
                            </motion.div>
                          ))}
                        </AnimatePresence>
                      </div>
                    )}
                  </div>
                </div>

                {/* Fixed Bottom Action Bar */}
                <div className="grid grid-cols-4 gap-4 h-[72px] shrink-0">
                  <StatusBar progress={progress} statusMsg={statusMsg} />
                  
                  {/* 输出格式选择 */}
                  <div className="flex flex-col justify-center">
                    <label className="text-[10px] font-bold text-slate-500 uppercase tracking-widest mb-1">输出格式</label>
                    <div className="flex gap-2">
                      <button
                        onClick={() => setOutputFormat('csv')}
                        className={`flex-1 px-3 py-1.5 rounded-lg text-xs font-bold transition-all ${
                          outputFormat === 'csv' 
                            ? 'bg-emerald-600/20 border border-emerald-500/30 text-emerald-400' 
                            : 'bg-slate-800/50 border border-white/10 text-slate-400 hover:text-white'
                        }`}
                      >
                        CSV
                      </button>
                      <button
                        onClick={() => setOutputFormat('xlsx')}
                        className={`flex-1 px-3 py-1.5 rounded-lg text-xs font-bold transition-all ${
                          outputFormat === 'xlsx' 
                            ? 'bg-blue-600/20 border border-blue-500/30 text-blue-400' 
                            : 'bg-slate-800/50 border border-white/10 text-slate-400 hover:text-white'
                        }`}
                      >
                        Excel
                      </button>
                    </div>
                    <p className="text-[9px] text-slate-600 mt-1">
                      {outputFormat === 'csv' ? '速度快，数据转为文本' : '保留原始数据类型'}
                    </p>
                  </div>
                  
                  <button 
                    onClick={executeMerge}
                    disabled={mergeFiles.length === 0}
                    className="h-full primary-button-gradient text-white rounded-xl font-black text-sm tracking-widest uppercase disabled:opacity-30 disabled:cursor-not-allowed flex items-center justify-center gap-2 group"
                  >
                    <Layers className="w-5 h-5 group-hover:rotate-12 transition-transform" />
                    开始合并
                  </button>
                </div>
              </motion.div>
            ) : (
              <motion.div 
                key="split"
                initial={{ opacity: 0, scale: 0.98 }}
                animate={{ opacity: 1, scale: 1 }}
                exit={{ opacity: 0, scale: 0.98 }}
                className="flex-1 flex flex-col gap-5 overflow-hidden"
              >
                {!splitFile ? (
                  <label className="flex-1 border-2 border-dashed border-white/10 rounded-2xl bg-slate-950/30 flex flex-col items-center justify-center group hover:border-blue-500/50 hover:bg-blue-500/5 transition-all cursor-pointer">
                    <input 
                      type="file" 
                      accept=".xlsx,.xls,.csv" 
                      className="hidden" 
                      onChange={handleSplitFileUpload}
                    />
                    <div className="p-6 rounded-full bg-blue-500/10 text-blue-400 mb-4 ring-1 ring-blue-500/20 group-hover:scale-110 transition-transform">
                      <Split className="w-10 h-10" />
                    </div>
                    <h3 className="text-lg font-bold text-slate-200 tracking-tight">选择需要拆分的目标文件</h3>
                    <p className="text-sm text-slate-500">支持对多层工作簿进行自动拆分</p>
                  </label>
                ) : (
                  <div className="flex-1 flex flex-col gap-5 overflow-hidden">
                    {/* Compact File Info Header */}
                    <div className="p-4 bg-slate-950/40 border border-white/5 rounded-2xl flex items-center justify-between shrink-0">
                      <div className="flex items-center gap-4">
                        <div className="p-2.5 bg-blue-500/10 rounded-xl border border-blue-500/20 text-blue-400">
                          <FileSpreadsheet className="w-5 h-5" />
                        </div>
                        <div className="min-w-0">
                          <p className="text-sm font-bold text-slate-200 truncate max-w-[300px]">{splitFile.name}</p>
                          <p className="text-[10px] font-mono text-slate-500">READY FOR DECOMPOSITION // {(splitFile.size / 1024 / 1024).toFixed(2)} MB</p>
                        </div>
                      </div>
                      <button 
                        onClick={() => { setSplitFile(null); setSplitWb(null); }} 
                        className="px-3 py-1.5 bg-white/5 hover:bg-red-500/10 border border-white/10 hover:border-red-500/20 rounded-lg text-slate-500 hover:text-red-400 text-[10px] font-bold uppercase transition-all"
                      >
                        更换文件
                      </button>
                    </div>

                    {/* Scrollable Configuration Area */}
                    <div className="flex-1 bg-slate-950/20 border border-white/5 rounded-2xl overflow-y-auto custom-scrollbar p-6">
                      <div className="space-y-6">
                        <div className="grid grid-cols-2 gap-6">
                          <div className="space-y-2">
                            <label className="text-[10px] font-bold text-slate-500 uppercase tracking-widest flex items-center gap-2">
                              <span>目标工作表</span>
                              <div className="h-px flex-1 bg-white/5"></div>
                            </label>
                            <div className="relative">
                              <select
                                value={splitConfigInput.sheetName}
                                onChange={(e) => setSplitConfigInput(prev => ({ ...prev, sheetName: e.target.value }))}
                                className="w-full bg-slate-900 border border-white/10 rounded-xl px-4 py-3 text-sm focus:ring-1 focus:ring-blue-500/50 outline-none appearance-none"
                              >
                                {splitWb?.SheetNames.map(name => <option key={name} value={name}>{name}</option>)}
                              </select>
                              <ChevronDown className="absolute right-4 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-500 pointer-events-none" />
                            </div>
                          </div>
                          
                          <div className="space-y-2">
                            <label className="text-[10px] font-bold text-slate-500 uppercase tracking-widest flex items-center gap-2">
                              <span>表头行数</span>
                              <div className="h-px flex-1 bg-white/5"></div>
                            </label>
                            <input
                              type="number"
                              min={1}
                              value={splitConfigInput.startRow}
                              onChange={(e) => setSplitConfigInput(prev => ({ ...prev, startRow: parseInt(e.target.value) || 1 }))}
                              className="w-full bg-slate-900 border border-white/10 rounded-xl px-4 py-3 text-sm focus:ring-1 focus:ring-blue-500/50 outline-none"
                            />
                            <p className="text-[10px] text-slate-600">每个子表将包含指定的表头行数</p>
                          </div>
                        </div>

                        <div className="space-y-2">
                          <label className="text-[10px] font-bold text-slate-500 uppercase tracking-widest flex items-center gap-2">
                            <span>依据列 (Pivot Segment)</span>
                            <div className="h-px flex-1 bg-white/5"></div>
                          </label>
                          <div className="relative">
                            <select 
                              value={splitConfig.columnIdx}
                              onChange={(e) => setSplitConfig(prev => ({ ...prev, columnIdx: parseInt(e.target.value) }))}
                              className="w-full bg-slate-900 border border-white/10 rounded-xl px-4 py-3 text-sm focus:ring-1 focus:ring-blue-500/50 outline-none appearance-none"
                            >
                              {splitWb && splitConfig.sheetName && (() => {
                                const ws = splitWb.Sheets[splitConfig.sheetName];
                                const rows = XLSX.utils.sheet_to_json(ws, { header: 1 }) as any[][];
                                const headers = rows[splitConfig.startRow - 1] || rows[0] || [];
                                return headers.map((h, i) => (
                                  <option key={i} value={i}>{h || `列 ${String.fromCharCode(65 + i)}`}</option>
                                ));
                              })()}
                            </select>
                            <ChevronDown className="absolute right-4 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-500 pointer-events-none" />
                          </div>
                          <p className="text-[10px] text-slate-600 flex items-center gap-1.5">
                            <Info className="w-3 h-3" />
                            引擎将根据此列的不同值，将数据拆分为多个独立的 CSV 文件
                          </p>
                        </div>
                      </div>
                    </div>
                  </div>
                )}

                {/* Fixed Bottom Action Bar */}
                <div className="grid grid-cols-3 gap-6 h-[72px] shrink-0">
                  <StatusBar progress={progress} statusMsg={statusMsg} />
                  <button 
                    onClick={executeSplit}
                    disabled={!splitFile}
                    className="h-full primary-button-gradient text-white rounded-xl font-black text-sm tracking-widest uppercase disabled:opacity-30 disabled:cursor-not-allowed flex items-center justify-center gap-2 group"
                  >
                    <Split className="w-5 h-5 group-hover:rotate-12 transition-transform" />
                    开始拆分
                  </button>
                </div>
              </motion.div>
            )}
          </AnimatePresence>
        </div>

        {/* Corner Accents */}
        <div className="absolute top-0 right-0 p-2 opacity-20 pointer-events-none">
          <div className="w-16 h-16 border-t border-r border-blue-400"></div>
        </div>
        <div className="absolute bottom-0 left-0 p-2 opacity-20 pointer-events-none">
          <div className="w-16 h-16 border-b border-l border-emerald-400"></div>
        </div>
      </motion.div>
    </div>
  );
}
