
import React, { useState, useCallback, useRef } from 'react';
import * as XLSX from 'xlsx';
import { 
  PlusIcon, 
  TrashIcon, 
  CheckCircleIcon,
  Cog6ToothIcon,
  CloudArrowUpIcon,
  ArrowPathIcon,
  TableCellsIcon,
  ExclamationTriangleIcon,
  XMarkIcon,
  EyeIcon,
  CommandLineIcon,
  DocumentDuplicateIcon,
  SparklesIcon,
  RocketLaunchIcon,
  TagIcon,
  ArrowDownTrayIcon
} from '@heroicons/react/24/outline';
import { generatePythonCode, DEFAULT_CONFIG } from './constants';
import { AppConfig, WordBank } from './types';

const CATEGORY_RULES = {
  材质: ["stainless steel", "metal", "glass", "plastic", "titanium", "iron", "steel", "silicone", "bpa free", "ceramic"],
  功能: ["insulated", "thermos", "leak proof", "spill proof", "vacuum", "keep hot", "keep cold", "double walled"],
  场景: ["school", "office", "travel", "sport", "gym", "hiking", "camping", "bike", "cup holder", "car"],
  配置: ["straw", "handle", "lid", "wide mouth", "narrow mouth", "spout", "filter", "chug"],
  人群: ["kids", "toddler", "baby", "children", "boy", "girl", "men", "women", "adults"],
  容量: ["oz", "ml", "ounce", "ounces", "large", "small", "big", "mini", "xl", "xxl", "tiny", "huge", "giant", "gallon", "liter"]
};

const extractTags = (keyword: string): string => {
  const kw = keyword.toLowerCase().trim();
  const matched: string[] = [];
  if (/\d+\s?oz|\d+\s?ml|\d+\s?ounce|\d+\s?ounces/i.test(kw)) matched.push("容量");
  for (const [category, patterns] of Object.entries(CATEGORY_RULES)) {
    if (patterns.some(p => kw.includes(p)) && !matched.includes(category)) {
      matched.push(category);
    }
  }
  return matched.length === 0 ? "基础分类" : matched.join("+");
};

const ResultCard: React.FC<{
  res: any;
  isSmall?: boolean;
  setPreviewData: (data: any) => void;
}> = ({ res, isSmall, setPreviewData }) => {
  const handleDownload = () => {
    try {
      const ws = XLSX.utils.json_to_sheet(res.data);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Results");
      XLSX.writeFile(wb, `${res.name.replace(/\s+/g, '_')}_${new Date().getTime()}.xlsx`);
    } catch (error) {
      console.error("Download failed:", error);
    }
  };

  return (
    <div className={`group bg-white rounded-3xl border border-slate-200 shadow-sm hover:shadow-md transition-all flex flex-col ${isSmall ? 'p-5 h-[180px]' : 'p-6 h-[240px]'}`}>
      <div className="text-center">
        <p className={`${isSmall ? 'text-[10px]' : 'text-xs'} font-bold text-slate-400 uppercase tracking-widest truncate`}>{res.name}</p>
      </div>
      
      <div className="flex-1 flex items-center justify-center">
        <span className={`${isSmall ? 'text-3xl' : 'text-4xl'} font-black text-slate-900 tabular-nums`}>
          {res.count.toLocaleString()}
        </span>
      </div>

      <div className={`grid grid-cols-2 gap-2 ${isSmall ? 'mt-3' : 'mt-5'}`}>
        <button 
          onClick={() => setPreviewData(res)} 
          className={`${isSmall ? 'py-2' : 'py-3'} bg-slate-50 text-slate-500 rounded-xl font-black text-[9px] uppercase tracking-widest hover:bg-slate-100 transition-all flex items-center justify-center active:scale-95`}
        >
          预览
        </button>
        <button 
          onClick={handleDownload}
          disabled={res.count === 0}
          className={`${isSmall ? 'py-2' : 'py-3'} text-white rounded-xl font-black text-[9px] uppercase tracking-widest shadow-sm transition-all flex items-center justify-center disabled:opacity-20 active:scale-95 ${
            res.color === 'red' ? 'bg-red-500 hover:bg-red-600' : 
            res.color === 'amber' ? 'bg-amber-500 hover:bg-amber-600' :
            'bg-indigo-600 hover:bg-indigo-700'
          }`}
        >
          导出
        </button>
      </div>
    </div>
  );
};

export default function LogicConfigurator() {
  const [config, setConfig] = useState<AppConfig>(DEFAULT_CONFIG);
  const [rawRows, setRawRows] = useState<any[]>([]);
  const [keywordColumn, setKeywordColumn] = useState<string>('');
  const [availableColumns, setAvailableColumns] = useState<string[]>([]);
  const [showColumnSelector, setShowColumnSelector] = useState(false);
  const [fileInfo, setFileInfo] = useState<any>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [results, setResults] = useState<any[]>([]);
  const [previewData, setPreviewData] = useState<any | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);

  const parseFile = (file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const workbook = XLSX.read(e.target?.result, { type: 'array' });
      const json: any[] = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], { defval: "" });
      setAvailableColumns(Object.keys(json[0]));
      setRawRows(json);
      setFileInfo({ name: file.name, count: json.length });
      const autoKey = Object.keys(json[0]).find(k => /keyword|关键词/i.test(k));
      if (autoKey) setKeywordColumn(autoKey);
      else setShowColumnSelector(true);
    };
    reader.readAsArrayBuffer(file);
  };

  const runProcessing = useCallback(() => {
    if (!rawRows.length || !keywordColumn) return;
    setIsProcessing(true);
    
    setTimeout(() => {
      const includeBanks = config.wordBanks.filter(b => b.type === 'include');
      const excludeBanks = config.wordBanks.filter(b => b.type === 'exclude');
      
      const negKeywords = excludeBanks.flatMap(b => b.keywords).map(k => k.toLowerCase().trim()).filter(k => !!k);
      const posKeywords = includeBanks.flatMap(b => b.keywords).map(k => k.toLowerCase().trim()).filter(k => !!k);
      
      const tableB: any[] = [];
      const tableA: any[] = [];
      const tableC: any[] = [];
      
      // Initialize group tables for both include and exclude banks
      const groupTables: { [key: string]: any[] } = {};
      config.wordBanks.forEach(bank => {
        groupTables[bank.id] = [];
      });

      rawRows.forEach(row => {
        const kw = String(row[keywordColumn] || '').toLowerCase();
        
        // 1. Check Exclusion
        let isExcluded = false;
        excludeBanks.forEach(bank => {
          const bankKeywords = bank.keywords.map(k => k.toLowerCase().trim()).filter(k => !!k);
          if (bankKeywords.some(neg => kw.includes(neg))) {
            isExcluded = true;
            groupTables[bank.id].push(row);
          }
        });

        if (isExcluded) {
          tableB.push(row);
        } else {
          // 2. Check Inclusion
          let isTarget = false;
          
          includeBanks.forEach(bank => {
            const bankKeywords = bank.keywords.map(k => k.toLowerCase().trim()).filter(k => !!k);
            if (bankKeywords.some(pos => kw.includes(pos))) {
              isTarget = true;
              groupTables[bank.id].push({ ...row, "自动标签": extractTags(kw) });
            }
          });

          if (isTarget) {
            tableA.push({ ...row, "自动标签": extractTags(kw) });
          } else {
            // 3. Pending
            tableC.push(row);
          }
        }
      });

      const finalResults = [
        { name: '目标词库 (Inclusion)', data: tableA, count: tableA.length, color: 'indigo' },
        { name: '否定词库 (Exclusion)', data: tableB, count: tableB.length, color: 'red' },
        { name: '长尾词库 (Pending)', data: tableC, count: tableC.length, color: 'amber' }
      ];

      // Add group-specific tables
      config.wordBanks.forEach(bank => {
        if (groupTables[bank.id].length > 0) {
          finalResults.push({
            name: `${bank.name}分群 (${bank.type === 'include' ? '包含' : '拦截'})`,
            data: groupTables[bank.id],
            count: groupTables[bank.id].length,
            color: bank.type === 'include' ? 'blue' : 'orange'
          });
        }
      });

      setResults(finalResults);
      setIsProcessing(false);
    }, 600);
  }, [rawRows, keywordColumn, config.wordBanks]);

  return (
    <div className="max-w-7xl mx-auto px-4 py-10 space-y-10 animate-in fade-in duration-500">
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
        <div className="lg:col-span-2 space-y-8">
           <section className="bg-white p-10 rounded-[2.5rem] border border-slate-200 shadow-sm">
             <div className="flex items-center justify-between mb-10">
                <div className="flex items-center space-x-3">
                  <div className="p-2 bg-indigo-50 rounded-xl text-indigo-600"><Cog6ToothIcon className="w-6 h-6" /></div>
                  <h3 className="text-xl font-black">词库逻辑配置</h3>
                </div>
                <button 
                  onClick={runProcessing}
                  disabled={isProcessing || !fileInfo}
                  className="px-10 py-4 bg-slate-900 text-white rounded-2xl font-black text-xs uppercase tracking-widest hover:bg-indigo-600 shadow-xl disabled:opacity-20"
                >
                  运行逻辑分析
                </button>
             </div>
             <div className="grid grid-cols-2 gap-8 mb-10">
                <div className="space-y-2">
                  <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">类目名称</label>
                  <input value={config.category} onChange={e => setConfig({...config, category: e.target.value})} className="w-full px-5 py-4 bg-slate-50 border border-slate-200 rounded-2xl font-bold" />
                </div>
                <div className="space-y-2">
                  <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest px-1">关键词列名</label>
                  <button onClick={() => fileInfo && setShowColumnSelector(true)} className="w-full px-5 py-4 border border-slate-200 rounded-2xl bg-white text-left font-bold">{keywordColumn || '未选定'}</button>
                </div>
             </div>
             <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
                <div className="space-y-6">
                   <h4 className="text-xs font-black uppercase text-indigo-600 tracking-widest flex items-center"><SparklesIcon className="w-4 h-4 mr-2" /> 包含逻辑</h4>
                   {config.wordBanks.filter(b => b.type === 'include').map(bank => (
                     <WordBankCard key={bank.id} bank={bank} onUpdate={u => setConfig({...config, wordBanks: config.wordBanks.map(b => b.id === bank.id ? {...b, ...u} : b)})} onRemove={() => setConfig({...config, wordBanks: config.wordBanks.filter(b => b.id !== bank.id)})} />
                   ))}
                </div>
                <div className="space-y-6">
                   <h4 className="text-xs font-black uppercase text-red-500 tracking-widest flex items-center"><ExclamationTriangleIcon className="w-4 h-4 mr-2" /> 排除逻辑</h4>
                   {config.wordBanks.filter(b => b.type === 'exclude').map(bank => (
                     <WordBankCard key={bank.id} bank={bank} onUpdate={u => setConfig({...config, wordBanks: config.wordBanks.map(b => b.id === bank.id ? {...b, ...u} : b)})} onRemove={() => setConfig({...config, wordBanks: config.wordBanks.filter(b => b.id !== bank.id)})} colorScheme="red" />
                   ))}
                </div>
             </div>
           </section>
        </div>

        <div className="space-y-8">
           <section className="bg-white p-8 rounded-[2.5rem] border border-slate-200 shadow-sm">
              <h3 className="text-lg font-black mb-8 flex items-center"><CloudArrowUpIcon className="w-5 h-5 mr-2 text-emerald-500" /> 数据导入</h3>
              <div onClick={() => fileInputRef.current?.click()} className="border-2 border-dashed border-slate-200 rounded-3xl p-10 text-center hover:bg-slate-50 cursor-pointer">
                 <input type="file" ref={fileInputRef} hidden onChange={e => parseFile(e.target.files?.[0]!)} />
                 {fileInfo ? <div className="text-sm font-black text-slate-800">{fileInfo.name} ({fileInfo.count} 行)</div> : <div className="text-xs text-slate-300 font-black uppercase tracking-widest">点击上传原始表格</div>}
              </div>
           </section>
        </div>
      </div>

      {results.length > 0 && (
        <section className="space-y-8 col-span-full">
          {/* 1. 总表汇总 */}
          <div className="space-y-4">
            <h3 className="text-2xl font-black text-slate-800 flex items-center space-x-2">
              <div className="w-1.5 h-6 bg-indigo-600 rounded-full" />
              <span>核心结果汇总</span>
            </h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
              {results.slice(0, 3).map((res, i) => (
                <ResultCard key={i} res={res} setPreviewData={setPreviewData} />
              ))}
            </div>
          </div>

          {/* 2. 包含分群 */}
          {results.slice(3).filter(r => r.name.includes('(包含)')).length > 0 && (
            <div className="space-y-4">
              <h3 className="text-2xl font-black text-slate-800 flex items-center space-x-2">
                <div className="w-1.5 h-6 bg-blue-500 rounded-full" />
                <span>包含逻辑分群</span>
              </h3>
              <div className="grid grid-cols-2 md:grid-cols-4 lg:grid-cols-6 gap-4">
                {results.slice(3).filter(r => r.name.includes('(包含)')).map((res, i) => (
                  <ResultCard key={i} res={res} isSmall setPreviewData={setPreviewData} />
                ))}
              </div>
            </div>
          )}

          {/* 3. 拦截分群 */}
          {results.slice(3).filter(r => r.name.includes('(拦截)')).length > 0 && (
            <div className="space-y-4">
              <h3 className="text-2xl font-black text-slate-800 flex items-center space-x-2">
                <div className="w-1.5 h-6 bg-red-500 rounded-full" />
                <span>拦截逻辑分群</span>
              </h3>
              <div className="grid grid-cols-2 md:grid-cols-4 lg:grid-cols-6 gap-4">
                {results.slice(3).filter(r => r.name.includes('(拦截)')).map((res, i) => (
                  <ResultCard key={i} res={res} isSmall setPreviewData={setPreviewData} />
                ))}
              </div>
            </div>
          )}
        </section>
      )}

      {previewData && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-8 bg-slate-900/80 backdrop-blur-md">
           <div className="bg-white rounded-[2.5rem] w-full max-w-6xl h-[70vh] flex flex-col overflow-hidden">
              <div className="p-8 border-b flex justify-between items-center">
                 <h3 className="text-xl font-black">{previewData.name}</h3>
                 <button onClick={() => setPreviewData(null)}><XMarkIcon className="w-8 h-8" /></button>
              </div>
              <div className="flex-1 overflow-auto p-8">
                 <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-slate-900 text-white text-[10px] uppercase font-black tracking-widest">
                        {Object.keys(previewData.data[0] || {}).map(k => <th key={k} className="px-6 py-4">{k}</th>)}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {previewData.data.slice(0, 50).map((row, i) => (
                        <tr key={i} className="hover:bg-slate-50 text-xs text-slate-600">
                          {Object.values(row).map((v, j) => <td key={j} className="px-6 py-3">{String(v)}</td>)}
                        </tr>
                      ))}
                    </tbody>
                 </table>
              </div>
           </div>
        </div>
      )}

      {showColumnSelector && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-sm p-4">
          <div className="bg-white rounded-[2rem] p-10 max-w-sm w-full shadow-2xl">
            <h3 className="text-xl font-black mb-8">指定关键词列</h3>
            <div className="grid gap-2 max-h-60 overflow-y-auto pr-2 custom-scrollbar">
              {availableColumns.map(c => (
                <button key={c} onClick={() => { setKeywordColumn(c); setShowColumnSelector(false); }} className="w-full py-4 px-6 border-2 border-slate-100 rounded-2xl text-left font-bold text-sm hover:border-indigo-600 transition-all">{c}</button>
              ))}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

const WordBankCard: React.FC<{
  bank: WordBank;
  onUpdate: (updates: Partial<WordBank>) => void;
  onRemove: () => void;
  colorScheme?: 'blue' | 'red';
}> = ({ bank, onUpdate, onRemove, colorScheme = 'blue' }) => {
  const [inputValue, setInputValue] = useState('');
  const add = () => {
    if (!inputValue.trim()) return;
    onUpdate({ keywords: [...new Set([...bank.keywords, ...inputValue.split(/[,，\n]/).map(s => s.trim()).filter(s => !!s)])] });
    setInputValue('');
  };
  return (
    <div className={`p-6 rounded-3xl border-2 transition-all ${colorScheme === 'blue' ? 'border-indigo-50 hover:border-indigo-100' : 'border-red-50 hover:border-red-100'}`}>
      <div className="flex justify-between items-center mb-4">
         <input value={bank.name} onChange={e => onUpdate({ name: e.target.value })} className="font-black text-xs uppercase outline-none bg-transparent flex-1" />
         <button onClick={onRemove} className="text-slate-200 hover:text-red-500"><TrashIcon className="w-4 h-4" /></button>
      </div>
      <div className="flex gap-2 mb-4">
        <input value={inputValue} onChange={e => setInputValue(e.target.value)} onKeyDown={e => e.key === 'Enter' && add()} placeholder="新增..." className="flex-1 px-4 py-2 bg-slate-50 border rounded-xl text-xs outline-none focus:border-indigo-400" />
        <button onClick={add} className={`px-4 py-2 rounded-xl text-white font-black text-[10px] uppercase tracking-widest ${colorScheme === 'blue' ? 'bg-indigo-600' : 'bg-red-500'}`}>添加</button>
      </div>
      <div className="flex flex-wrap gap-1.5">
        {bank.keywords.map(kw => (
          <span key={kw} className="px-2 py-1 bg-white border border-slate-100 rounded-lg text-[10px] font-bold text-slate-500 flex items-center">
            {kw}
            <button onClick={() => onUpdate({ keywords: bank.keywords.filter(k => k !== kw) })} className="ml-1 text-slate-300 hover:text-red-500"><XMarkIcon className="w-3 h-3" /></button>
          </span>
        ))}
      </div>
    </div>
  );
};
