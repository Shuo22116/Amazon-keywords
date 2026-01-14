
import React, { useState, useCallback, useRef, useEffect } from 'react';
import * as XLSX from 'xlsx';
import { 
  CloudArrowUpIcon, 
  TableCellsIcon, 
  AdjustmentsHorizontalIcon, 
  ArrowDownTrayIcon,
  XMarkIcon,
  MagnifyingGlassIcon,
  FunnelIcon,
  DocumentArrowDownIcon,
  CheckCircleIcon,
  ExclamationTriangleIcon,
  ArrowPathIcon, 
  ChevronLeftIcon,
  ChevronRightIcon,
  EyeIcon,
  ChartBarIcon,
  TagIcon,
  NoSymbolIcon,
  BeakerIcon,
  SparklesIcon,
  PlusIcon
} from '@heroicons/react/24/outline';

interface ABADataRow {
  [key: string]: any;
}

interface Dictionary {
  [key: string]: string[];
}

interface CategoryConfig {
  id: string;
  label: string;
  icon: React.ReactNode;
  isCustom?: boolean;
}

interface WordFreq {
  word: string;
  count: number;
  percentage: number;
}

export default function ABAInsight() {
  const [fileData, setFileData] = useState<ABADataRow[]>([]);
  const [columns, setColumns] = useState<string[]>([]);
  const [searchTermCol, setSearchTermCol] = useState('');
  const [rankCol, setRankCol] = useState('');
  const [isUploading, setIsUploading] = useState(false);
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [fileInfo, setFileInfo] = useState<{ name: string; size: number } | null>(null);

  // 1. 词库管理状态
  const [dictionary, setDictionary] = useState<Dictionary>({
    primaryAnchors: ['tumbler', 'bottle', 'flask', 'mug', 'cup', 'jug', 'thermos', 'carafe'],
    secondaryAnchors: ['lid', 'straw', 'handle', 'sleeve', 'boot', 'brush', 'replacement'],
    materials: ['stainless', 'steel', 'metal', 'iron', 'ceramic', 'glass'],
    attributes: ['insulated', 'vacuum', '40oz', '30oz', '40 ounce', '30 ounce', 'leakproof', 'double wall'],
    negatives: ['glass', 'plastic', 'used', 'cheap', 'bulk', 'custom']
  });

  const [categoryConfig, setCategoryConfig] = useState<CategoryConfig[]>([
    { id: 'primaryAnchors', label: '品名锚点', icon: <BeakerIcon className="w-3 h-3 mr-1" /> },
    { id: 'secondaryAnchors', label: '配件/周边', icon: <PlusIcon className="w-3 h-3 mr-1" /> },
    { id: 'materials', label: '核心材质', icon: <TableCellsIcon className="w-3 h-3 mr-1" /> },
    { id: 'attributes', label: '属性/规格', icon: <AdjustmentsHorizontalIcon className="w-3 h-3 mr-1" /> },
    { id: 'negatives', label: '否定词库', icon: <NoSymbolIcon className="w-3 h-3 mr-1" /> }
  ]);

  const [activeDictTab, setActiveDictTab] = useState('primaryAnchors');
  const [dictInput, setDictInput] = useState('');
  const [showAddCategoryModal, setShowAddCategoryModal] = useState(false);
  const [newCategoryName, setNewCategoryName] = useState('');

  // 2. 分析结果状态
  const [wordFreqs, setWordFreqs] = useState<WordFreq[]>([]);
  const [processedData, setProcessedData] = useState<ABADataRow[]>([]);
  const [showPreviewModal, setShowPreviewModal] = useState(false);
  const [showWordFreqModal, setShowWordFreqModal] = useState(false);
  const [currentPage, setCurrentPage] = useState(1);
  const [wordFreqCurrentPage, setWordFreqCurrentPage] = useState(1);
  const pageSize = 50;

  // 自动识别列
  useEffect(() => {
    if (columns.length > 0) {
      const st = columns.find(c => /search term|关键词|搜索词/i.test(c));
      const r = columns.find(c => /rank|排名|aba/i.test(c));
      if (st) setSearchTermCol(st);
      if (r) setRankCol(r);
    }
  }, [columns]);

  // 处理文件上传
  const handleFileUpload = (file: File) => {
    setIsUploading(true);
    setError(null);
    
    // 使用 setTimeout 确保 UI 能够渲染出加载状态
    setTimeout(() => {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target?.result as ArrayBuffer);
          const workbook = XLSX.read(data, { type: 'array' });
          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];
          const json = XLSX.utils.sheet_to_json(worksheet, { defval: '', raw: false }) as ABADataRow[];

          if (json.length > 0) {
            setFileData(json);
            setColumns(Object.keys(json[0]));
            setFileInfo({ name: file.name, size: file.size });
          } else {
            setError('文件内容为空');
          }
        } catch (err) {
          setError('文件解析失败，请检查格式');
        } finally {
          setIsUploading(false);
        }
      };
      reader.readAsArrayBuffer(file);
    }, 100);
  };

  // 词频统计逻辑
  const analyzeWordFreq = useCallback((data: ABADataRow[], col: string) => {
    if (!col) return;
    const counts: Record<string, number> = {};
    let totalWords = 0;

    data.forEach(row => {
      const term = String(row[col] || '').toLowerCase();
      const words = term.replace(/[^\w\s]/g, ' ').split(/\s+/).filter(w => w.length > 1);
      words.forEach(w => {
        counts[w] = (counts[w] || 0) + 1;
        totalWords++;
      });
    });

    const freqs: WordFreq[] = Object.entries(counts)
      .map(([word, count]) => ({
        word,
        count,
        percentage: (count / data.length) * 100
      }))
      .sort((a, b) => b.count - a.count);

    setWordFreqs(freqs);
    setWordFreqCurrentPage(1);
  }, []);

  // 核心算法逻辑
  const processLogic = useCallback(() => {
    if (!fileData.length || !searchTermCol || !rankCol) return;

    setIsAnalyzing(true);
    
    // 使用 setTimeout 确保 UI 能渲染出加载状态
    setTimeout(() => {
      analyzeWordFreq(fileData, searchTermCol);

      const processed = fileData.map(row => {
        const term = String(row[searchTermCol] || '').toLowerCase();
        const rank = parseInt(String(row[rankCol] || '').replace(/[^\d]/g, '')) || 0;

        // 命中检测
        const hits: Record<string, string[]> = {};
        categoryConfig.forEach(cat => {
          hits[cat.id] = (dictionary[cat.id] || []).filter(w => term.includes(w.toLowerCase()));
        });

        const hitNegatives = hits['negatives'] || [];
        
        // 正向词根总计：除否定词库外的所有命中词根
        const positiveCategories = categoryConfig.filter(cat => cat.id !== 'negatives');
        const totalPositiveHits = positiveCategories.reduce((sum, cat) => sum + hits[cat.id].length, 0);

        // 1. 相关性判定
        let relevance = ' '; // 默认为空格（原“中性/空白”）
        if (hitNegatives.length > 0) {
          relevance = '不相关';
        } else if (totalPositiveHits >= 3) {
          relevance = '高相关';
        } else if (totalPositiveHits >= 1) {
          relevance = '低相关';
        }

        // 2. 词大小判定
        let rankLevel = '长尾词';
        if (rank > 0 && rank < 50000) {
          rankLevel = '大词';
        } else if (rank >= 50000 && rank < 200000) {
          rankLevel = '中词';
        }

        // 3. 投放建议
        let suggestion = '打收录建议';
        if (relevance === '不相关') {
          suggestion = '排除/否定';
        } else if (relevance === '低相关') {
          suggestion = '低价捡漏词';
        } else if (relevance === '高相关') {
          if (rankLevel === '大词') suggestion = '主关键词';
          else if (rankLevel === '中词') suggestion = '建议投放';
          else suggestion = '建议精准投放';
        }

        // 拼接命中词根
        const hitDetails = categoryConfig.map(cat => {
          const catHits = hits[cat.id];
          if (catHits.length === 0) return null;
          return catHits.map(w => `[${cat.label}]${w}`);
        }).filter(Boolean).flat().join(', ');

        // 重构行数据顺序：原始数据 -> 找到关键词列 -> 插入分析结果 -> 剩余原始数据
        const newRow: ABADataRow = {};
        Object.keys(row).forEach(key => {
          newRow[key] = row[key];
          if (key === searchTermCol) {
            newRow['相关性'] = relevance;
            newRow['词分类'] = rankLevel;
            newRow['投放建议'] = suggestion;
            newRow['命中词根'] = hitDetails;
          }
        });

        return newRow;
      });

      setProcessedData(processed);
      setIsAnalyzing(false);
    }, 100);
  }, [fileData, searchTermCol, rankCol, dictionary, analyzeWordFreq, categoryConfig]);

  useEffect(() => {
    processLogic();
  }, [processLogic]);

  // 3. 弹窗滚动锁定
  useEffect(() => {
    const isModalOpen = showPreviewModal || showWordFreqModal || showAddCategoryModal;
    if (isModalOpen) {
      document.body.style.overflow = 'hidden';
    } else {
      document.body.style.overflow = '';
    }
    return () => {
      document.body.style.overflow = '';
    };
  }, [showPreviewModal, showWordFreqModal, showAddCategoryModal]);

  // 词库管理：添加词根
  const addDictWord = () => {
    if (!dictInput.trim()) return;
    const words = dictInput.split(/[,，\n]/).map(w => w.trim()).filter(w => !!w);
    setDictionary(prev => ({
      ...prev,
      [activeDictTab]: [...new Set([...prev[activeDictTab], ...words])]
    }));
    setDictInput('');
  };

  // 词库管理：删除词根
  const removeDictWord = (word: string) => {
    setDictionary(prev => ({
      ...prev,
      [activeDictTab]: prev[activeDictTab].filter(w => w !== word)
    }));
  };

  // 词库管理：添加新分类
  const addNewCategory = () => {
    if (!newCategoryName.trim()) return;
    const id = `custom_${Date.now()}`;
    const newCat: CategoryConfig = {
      id,
      label: newCategoryName.trim(),
      icon: <TagIcon className="w-3 h-3 mr-1" />,
      isCustom: true
    };
    
    setCategoryConfig(prev => [...prev, newCat]);
    setDictionary(prev => ({ ...prev, [id]: [] }));
    setActiveDictTab(id);
    setNewCategoryName('');
    setShowAddCategoryModal(false);
  };

  // 词库管理：删除分类
  const removeCategory = (id: string) => {
    if (id === activeDictTab) {
      setActiveDictTab('primaryAnchors');
    }
    setCategoryConfig(prev => prev.filter(c => c.id !== id));
    setDictionary(prev => {
      const next = { ...prev };
      delete next[id];
      return next;
    });
  };

  const downloadResults = () => {
    if (!processedData.length) return;
    const ws = XLSX.utils.json_to_sheet(processedData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "ABA分析结果");
    XLSX.writeFile(wb, `ABA分析结果_${new Date().getTime()}.xlsx`);
  };

  const downloadWordFreq = () => {
    if (!wordFreqs.length) return;
    const data = wordFreqs.map(wf => ({
      '单词 (Word)': wf.word,
      '频次 (Count)': wf.count,
      '占比 (Percentage)': `${wf.percentage.toFixed(2)}%`
    }));
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "词频统计");
    XLSX.writeFile(wb, `词频统计_${new Date().getTime()}.xlsx`);
  };

  return (
    <div className="flex flex-col h-full bg-[#F8FAFC] overflow-hidden">
      {/* 顶部标题栏 - 参考 AdFilter 风格 */}
      <div className="flex items-center justify-between px-8 py-6">
        <div className="flex items-center space-x-5">
          <div className="w-12 h-12 bg-indigo-50 text-indigo-600 rounded-2xl flex items-center justify-center shadow-sm shadow-indigo-100/50">
            <BeakerIcon className="w-6 h-6" />
          </div>
          <div>
            <h2 className="text-2xl font-black tracking-tight text-slate-800 uppercase">ABA 关键词洞察</h2>
            <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mt-1">基于词根打标体系 · 智能投放决策模型 · 数据看板展示</p>
          </div>
        </div>
      </div>

      <main className="flex-1 overflow-y-auto custom-scrollbar p-8 space-y-8 pt-0">
        {/* 上半部分：配置区域 (左右布局) */}
        <div className="grid grid-cols-12 gap-8">
          {/* 左侧：数据上传与字段映射 (4/12) */}
          <div className="col-span-12 lg:col-span-4 space-y-8">
            <div className="bg-white rounded-[2rem] p-8 border border-slate-100 shadow-sm space-y-8">
              {/* 数据上传 */}
              <div className="space-y-4">
                <div className="flex items-center justify-between">
                  <h3 className="text-xs font-black text-slate-900 uppercase tracking-widest flex items-center">
                    <CloudArrowUpIcon className="w-4 h-4 mr-2 text-indigo-600" />
                    数据源上传
                  </h3>
                  {fileInfo && (
                    <span className="text-[9px] font-bold text-emerald-500 bg-emerald-50 px-2 py-0.5 rounded-full border border-emerald-100">已就绪</span>
                  )}
                </div>
                
                <div 
                  onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
                  onDragLeave={() => setIsDragging(false)}
                  onDrop={(e) => {
                    e.preventDefault();
                    setIsDragging(false);
                    const file = e.dataTransfer.files[0];
                    if (file) handleFileUpload(file);
                  }}
                  className={`border-2 border-dashed rounded-2xl p-8 transition-all cursor-pointer flex flex-col items-center justify-center text-center group min-h-[160px] ${
                    isDragging ? 'border-indigo-500 bg-indigo-50 shadow-inner' : 'border-slate-100 hover:border-indigo-200 hover:bg-slate-50'
                  }`}
                  onClick={() => document.getElementById('aba-upload')?.click()}
                >
                  <input 
                    id="aba-upload" 
                    type="file" 
                    className="hidden" 
                    accept=".xlsx,.csv"
                    onChange={(e) => e.target.files?.[0] && handleFileUpload(e.target.files[0])}
                  />
                  <div className={`w-12 h-12 rounded-2xl flex items-center justify-center mb-4 transition-all duration-300 ${(isUploading || isAnalyzing) ? 'bg-indigo-600 scale-90' : 'bg-slate-50 group-hover:bg-white group-hover:shadow-lg'}`}>
              {(isUploading || isAnalyzing) ? <ArrowPathIcon className="w-6 h-6 text-white animate-spin" /> : <TableCellsIcon className="w-6 h-6 text-slate-400 group-hover:text-indigo-600" />}
            </div>
                  <p className="text-[11px] font-black text-slate-600 leading-relaxed max-w-[200px] truncate">
                    {fileInfo ? fileInfo.name : '点击或拖拽 Amazon/极目 文件'}
                  </p>
                  <p className="text-[9px] text-slate-400 mt-1 uppercase tracking-tighter">支持 XLSX / CSV 格式</p>
                </div>
                {error && <p className="mt-2 text-[9px] font-bold text-red-500 flex items-center bg-red-50 p-2 rounded-lg border border-red-100"><ExclamationTriangleIcon className="w-3 h-3 mr-1" />{error}</p>}
              </div>

              {/* 字段映射 */}
              <div className="space-y-4 pt-4 border-t border-slate-50">
                <h3 className="text-xs font-black text-slate-900 uppercase tracking-widest flex items-center">
                  <AdjustmentsHorizontalIcon className="w-4 h-4 mr-2 text-indigo-600" />
                  智能字段识别
                </h3>
                <div className="grid grid-cols-1 gap-4">
                  <div className="space-y-2">
                    <label className="text-[9px] font-black text-slate-400 uppercase tracking-widest ml-1 flex items-center">
                      关键词列 <span className="text-indigo-500 ml-1">Search Term</span>
                    </label>
                    <div className="relative group">
                      <select 
                        value={searchTermCol} 
                        onChange={e => setSearchTermCol(e.target.value)}
                        className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-[10px] font-bold text-slate-700 outline-none focus:ring-2 focus:ring-indigo-500/10 focus:border-indigo-500 transition-all appearance-none cursor-pointer pr-10"
                      >
                        <option value="">自动检测或手动选择...</option>
                        {columns.map(c => <option key={c} value={c}>{c}</option>)}
                      </select>
                      <div className="absolute right-4 top-1/2 -translate-y-1/2 pointer-events-none text-slate-400 group-hover:text-indigo-500 transition-colors">
                        <FunnelIcon className="w-3.5 h-3.5" />
                      </div>
                    </div>
                  </div>
                  <div className="space-y-2">
                    <label className="text-[9px] font-black text-slate-400 uppercase tracking-widest ml-1 flex items-center">
                      ABA 排名列 <span className="text-indigo-500 ml-1">Frequency Rank</span>
                    </label>
                    <div className="relative group">
                      <select 
                        value={rankCol} 
                        onChange={e => setRankCol(e.target.value)}
                        className="w-full bg-slate-50 border border-slate-100 rounded-xl px-4 py-3 text-[10px] font-bold text-slate-700 outline-none focus:ring-2 focus:ring-indigo-500/10 focus:border-indigo-500 transition-all appearance-none cursor-pointer pr-10"
                      >
                        <option value="">自动检测或手动选择...</option>
                        {columns.map(c => <option key={c} value={c}>{c}</option>)}
                      </select>
                      <div className="absolute right-4 top-1/2 -translate-y-1/2 pointer-events-none text-slate-400 group-hover:text-indigo-500 transition-colors">
                        <ChartBarIcon className="w-3.5 h-3.5" />
                      </div>
                    </div>
                  </div>
                </div>
              </div>
            </div>
          </div>

          {/* 右侧：词库打标配置 (8/12) */}
          <div className="col-span-12 lg:col-span-8">
            <div className="bg-white rounded-[2rem] p-8 border border-slate-100 shadow-sm h-full flex flex-col">
              <div className="flex items-center justify-between mb-8">
                <div className="flex items-center space-x-4">
                  <div className="w-12 h-12 bg-indigo-50 text-indigo-600 rounded-2xl flex items-center justify-center shadow-inner">
                    <TagIcon className="w-6 h-6" />
                  </div>
                  <div>
                    <h3 className="text-lg font-black text-slate-800 tracking-tight uppercase italic">词库打标体系配置</h3>
                    <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mt-0.5">实时更新词根，即刻反馈分析结果</p>
                  </div>
                </div>
                
                <div className="bg-slate-50 rounded-2xl p-1.5 flex gap-1 border border-slate-100 items-center overflow-x-auto custom-scrollbar no-scrollbar max-w-[600px]">
                  {categoryConfig.map(tab => (
                    <div key={tab.id} className="relative group">
                      <button
                        onClick={() => setActiveDictTab(tab.id)}
                        className={`px-4 py-2 rounded-xl text-[10px] font-black uppercase tracking-wider transition-all flex items-center whitespace-nowrap ${
                          activeDictTab === tab.id 
                            ? 'bg-white text-indigo-600 shadow-md shadow-indigo-50' 
                            : 'text-slate-400 hover:text-slate-600 hover:bg-slate-100/50'
                        }`}
                      >
                        {tab.icon}
                        {tab.label}
                      </button>
                      {tab.isCustom && (
                        <button 
                          onClick={(e) => { e.stopPropagation(); removeCategory(tab.id); }}
                          className="absolute -top-1 -right-1 w-4 h-4 bg-red-500 text-white rounded-full flex items-center justify-center opacity-0 group-hover:opacity-100 transition-opacity shadow-sm"
                        >
                          <XMarkIcon className="w-2.5 h-2.5" />
                        </button>
                      )}
                    </div>
                  ))}
                  <button 
                    onClick={() => setShowAddCategoryModal(true)}
                    className="p-2 text-slate-400 hover:text-indigo-600 hover:bg-white rounded-xl transition-all"
                    title="添加新分类"
                  >
                    <PlusIcon className="w-4 h-4" />
                  </button>
                </div>
              </div>

              <div className="flex-1 flex flex-col space-y-6">
                <div className="flex gap-4">
                  <div className="flex-1 relative">
                    <input 
                      value={dictInput}
                      onChange={e => setDictInput(e.target.value)}
                      onKeyDown={e => e.key === 'Enter' && addDictWord()}
                      placeholder="输入词根（支持逗号或回车分隔多个词）..."
                      className="w-full bg-slate-50 border border-slate-100 rounded-2xl px-6 py-4 text-[11px] font-bold outline-none focus:ring-4 focus:ring-indigo-500/5 focus:border-indigo-500 transition-all shadow-inner"
                    />
                    <div className="absolute right-4 top-1/2 -translate-y-1/2 text-slate-300">
                      <SparklesIcon className="w-4 h-4" />
                    </div>
                  </div>
                  <button 
                    onClick={addDictWord} 
                    className="px-8 bg-indigo-600 text-white rounded-2xl font-black text-[11px] uppercase tracking-widest hover:bg-indigo-700 transition-all active:scale-95 shadow-lg shadow-indigo-100 flex items-center"
                  >
                    <PlusIcon className="w-5 h-5 mr-2" />
                    添加词根
                  </button>
                </div>
                
                <div className="flex-1 bg-slate-50/50 rounded-[1.5rem] p-6 border border-slate-100 border-dashed overflow-y-auto custom-scrollbar max-h-[300px]">
                  {dictionary[activeDictTab].length > 0 ? (
                    <div className="flex flex-wrap gap-3">
                      {dictionary[activeDictTab].map(word => (
                        <span key={word} className="pl-4 pr-2 py-2.5 bg-white border border-slate-100 text-slate-700 text-[10px] font-black rounded-xl flex items-center group hover:border-indigo-200 hover:shadow-sm transition-all shadow-sm shadow-slate-100/50">
                          {word}
                          <button 
                            onClick={() => removeDictWord(word)} 
                            className="ml-3 w-6 h-6 rounded-lg flex items-center justify-center opacity-0 group-hover:opacity-100 text-slate-300 hover:bg-red-50 hover:text-red-500 transition-all"
                          >
                            <XMarkIcon className="w-4 h-4" />
                          </button>
                        </span>
                      ))}
                    </div>
                  ) : (
                    <div className="h-full flex flex-col items-center justify-center text-slate-300 space-y-2 opacity-50">
                      <TagIcon className="w-8 h-8" />
                      <p className="text-[10px] font-black uppercase tracking-[0.2em]">暂无词根数据</p>
                    </div>
                  )}
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* 下半部分：分析结果区域 (左右布局) */}
        <div className="grid grid-cols-12 gap-8 pb-8">
          {/* 词频统计表 (5/12) */}
          <div className="col-span-12 lg:col-span-5">
            <div className="bg-white rounded-[2.5rem] p-8 border border-slate-100 shadow-sm flex flex-col h-[600px]">
              <div className="flex items-center justify-between mb-8">
                <div className="flex items-center space-x-4">
                  <div className="w-10 h-10 bg-slate-900 text-white rounded-xl flex items-center justify-center shadow-lg shadow-slate-200">
                    <SparklesIcon className="w-5 h-5" />
                  </div>
                  <div>
                    <h3 className="text-lg font-black text-slate-800 tracking-tight uppercase italic">词频热度</h3>
                    <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mt-0.5">
                      Search Term<br />
                      单词分布透视
                    </p>

                  </div>
                </div>

                {wordFreqs.length > 0 && (
                  <div className="flex items-center bg-slate-50 rounded-2xl p-1 border border-slate-100">
                    <button 
                      onClick={() => setShowWordFreqModal(true)}
                      className="px-4 py-2 text-slate-600 rounded-xl font-black text-[10px] uppercase tracking-widest hover:bg-white hover:text-indigo-600 hover:shadow-sm transition-all flex items-center"
                    >
                      <EyeIcon className="w-4 h-4 mr-2" />
                      全量预览
                    </button>
                    <button 
                      onClick={downloadWordFreq}
                      className="px-5 py-2 bg-slate-900 text-white rounded-xl font-black text-[10px] uppercase tracking-widest hover:bg-indigo-600 transition-all shadow-lg shadow-slate-200 flex items-center active:scale-95 ml-1"
                    >
                      <DocumentArrowDownIcon className="w-4 h-4 mr-2" />
                      导出词频
                    </button>
                  </div>
                )}
              </div>

              <div className="flex-1 overflow-auto custom-scrollbar rounded-3xl border border-slate-50 bg-slate-50/30">
                <table className="w-full text-left border-collapse">
                  <thead className="sticky top-0 z-10 bg-white">
                    <tr className="text-[9px] font-black text-slate-400 uppercase tracking-[0.15em] border-b border-slate-100">
                      <th className="px-8 py-5">单词 (Word)</th>
                      <th className="px-8 py-5">频次</th>
                      <th className="px-8 py-5 text-right pr-12">热度分布</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-50 bg-white">
                    {wordFreqs.slice(0, 100).map((wf, i) => (
                      <tr key={i} className="hover:bg-slate-50/80 transition-colors group">
                        <td className="px-8 py-4 text-[11px] font-black text-slate-700">{wf.word}</td>
                        <td className="px-8 py-4">
                          <div className="flex flex-col">
                            <span className="text-[11px] font-black text-slate-900 tabular-nums">{wf.count.toLocaleString()}</span>
                            <span className="text-[9px] font-bold text-slate-400 tabular-nums">{wf.percentage.toFixed(1)}%</span>
                          </div>
                        </td>
                        <td className="px-8 py-4 pr-12">
                          <div className="flex items-center justify-end space-x-3">
                            <div className="flex-1 max-w-[120px] h-2 bg-slate-100 rounded-full overflow-hidden shadow-inner">
                              <div 
                                className="h-full bg-gradient-to-r from-indigo-400 to-indigo-600 rounded-full transition-all duration-1000 ease-out group-hover:from-indigo-500 group-hover:to-purple-600" 
                                style={{ width: `${Math.min(100, (wf.count / wordFreqs[0].count) * 100)}%` }} 
                              />
                            </div>
                          </div>
                        </td>
                      </tr>
                    ))}
                    {wordFreqs.length === 0 && (
                      <tr>
                        <td colSpan={3} className="py-32 text-center">
                          <div className="flex flex-col items-center justify-center space-y-4 opacity-20">
                            <ArrowPathIcon className="w-10 h-10 animate-spin-slow" />
                            <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest italic">等待数据分析中...</p>
                          </div>
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          </div>

          {/* 决策结果看板 (7/12) */}
          <div className="col-span-12 lg:col-span-7">
            <div className="bg-white rounded-[2.5rem] p-8 border border-slate-100 shadow-sm flex flex-col h-[600px]">
              <div className="flex items-center justify-between mb-8">
                <div className="flex items-center space-x-4">
                  <div className="w-10 h-10 bg-indigo-600 text-white rounded-xl flex items-center justify-center shadow-lg shadow-indigo-100">
                    <ChartBarIcon className="w-5 h-5" />
                  </div>
                  <div>
                    <h3 className="text-lg font-black text-slate-800 tracking-tight uppercase italic">智能分析决策结果</h3>
                    <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mt-0.5">已根据词根相关性矩阵自动分类</p>
                  </div>
                </div>

                {processedData.length > 0 && (
                  <div className="flex items-center bg-slate-50 rounded-2xl p-1 border border-slate-100">
                    <button 
                      onClick={() => setShowPreviewModal(true)}
                      className="px-4 py-2 text-slate-600 rounded-xl font-black text-[10px] uppercase tracking-widest hover:bg-white hover:text-indigo-600 hover:shadow-sm transition-all flex items-center"
                    >
                      <EyeIcon className="w-4 h-4 mr-2" />
                      结果明细
                    </button>
                    <button 
                      onClick={downloadResults}
                      className="px-5 py-2 bg-slate-900 text-white rounded-xl font-black text-[10px] uppercase tracking-widest hover:bg-indigo-600 transition-all shadow-lg shadow-slate-200 flex items-center active:scale-95 ml-1"
                    >
                      <DocumentArrowDownIcon className="w-4 h-4 mr-2" />
                      导出报表
                    </button>
                  </div>
                )}
              </div>

              <div className="flex-1 grid grid-cols-2 gap-6 overflow-y-auto custom-scrollbar pr-2">
                {/* 统计概览卡片 */}
                {[
                  { label: '高相关词', count: processedData.filter(d => d['相关性'] === '高相关').length, color: 'bg-emerald-50 text-emerald-600 border-emerald-100', icon: <CheckCircleIcon className="w-5 h-5" /> },
                  { label: '低相关词', count: processedData.filter(d => d['相关性'] === '低相关').length, color: 'bg-amber-50 text-amber-600 border-amber-100', icon: <FunnelIcon className="w-5 h-5" /> },
                  { label: '不相关词', count: processedData.filter(d => d['相关性'] === '不相关').length, color: 'bg-red-50 text-red-600 border-red-100', icon: <NoSymbolIcon className="w-5 h-5" /> },
                  { label: '空白/中性', count: processedData.filter(d => d['相关性'] === '中性/空白').length, color: 'bg-slate-50 text-slate-500 border-slate-100', icon: <TableCellsIcon className="w-5 h-5" /> }
                ].map((stat, i) => (
                  <div key={i} className={`${stat.color} border rounded-3xl p-6 flex items-center justify-between shadow-sm transition-all hover:scale-[1.02]`}>
                    <div className="space-y-1">
                      <p className="text-[10px] font-black uppercase tracking-widest opacity-70">{stat.label}</p>
                      <p className="text-3xl font-black tabular-nums">{stat.count.toLocaleString()}</p>
                    </div>
                    <div className="w-12 h-12 rounded-2xl bg-white/50 flex items-center justify-center shadow-inner">
                      {stat.icon}
                    </div>
                  </div>
                ))}

                {/* 投放建议分布 */}
                <div className="col-span-2 bg-slate-50 rounded-3xl p-8 border border-slate-100 space-y-6">
                  <h4 className="text-[11px] font-black text-slate-900 uppercase tracking-widest flex items-center">
                    <SparklesIcon className="w-4 h-4 mr-2 text-indigo-500" />
                    投放策略分布建议
                  </h4>
                  <div className="space-y-4">
                    {[
                      { label: '主关键词 (核心流量)', val: '主关键词', color: 'bg-indigo-600' },
                      { label: '建议精准投放 (高转化)', val: '建议精准投放', color: 'bg-indigo-400' },
                      { label: '建议投放 (潜力词)', val: '建议投放', color: 'bg-emerald-500' },
                      { label: '低价捡漏词 (长尾词)', val: '低价捡漏词', color: 'bg-amber-500' },
                      { label: '排除/否定 (无效流量)', val: '排除/否定', color: 'bg-red-500' }
                    ].map((s, i) => {
                      const count = processedData.filter(d => d['投放建议'] === s.val).length;
                      const pct = processedData.length ? (count / processedData.length) * 100 : 0;
                      return (
                        <div key={i} className="space-y-2">
                          <div className="flex justify-between items-end">
                            <span className="text-[10px] font-black text-slate-600 uppercase tracking-tighter">{s.label}</span>
                            <div className="flex items-center space-x-2">
                              <span className="text-[10px] font-black text-slate-900 tabular-nums">{count}</span>
                              <span className="text-[9px] font-bold text-slate-400 tabular-nums">({pct.toFixed(1)}%)</span>
                            </div>
                          </div>
                          <div className="w-full h-2.5 bg-white rounded-full overflow-hidden shadow-inner border border-slate-100/50 p-0.5">
                            <div className={`h-full ${s.color} rounded-full transition-all duration-1000 ease-out`} style={{ width: `${pct}%` }} />
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>
      </main>

      {/* 预览弹窗 */}
      {showPreviewModal && processedData.length > 0 && (
        <div className="fixed top-20 inset-x-0 bottom-0 z-50 flex items-center justify-center p-8 bg-white/5 backdrop-blur-xl animate-in fade-in duration-300">
          <div className="bg-white rounded-[3rem] w-full max-w-7xl h-[90vh] flex flex-col overflow-hidden shadow-[0_32px_64px_-12px_rgba(0,0,0,0.14)] border border-slate-100">
            <div className="px-12 py-6 border-b border-slate-100 flex items-center justify-between bg-white">
              <div>
                <h3 className="text-2xl font-black text-slate-800 tracking-tight uppercase italic">ABA 分析结果明细预览</h3>
                <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mt-1 flex items-center italic">
                  <span className="w-2 rounded-full bg-indigo-500 mr-2 animate-pulse" />
                  共计 {processedData.length} 条数据，每页显示 {pageSize} 条
                </p>
              </div>
              <div className="flex items-center space-x-4">
                <button 
                  onClick={downloadResults}
                  className="px-6 py-2.5 bg-slate-900 text-white rounded-xl font-black text-[10px] uppercase tracking-widest hover:bg-slate-800 transition-all shadow-sm flex items-center active:scale-95"
                >
                  <DocumentArrowDownIcon className="w-4 h-4 mr-2" />
                  导出结果
                </button>
                <button 
                  onClick={() => setShowPreviewModal(false)} 
                  className="w-10 h-10 bg-slate-50 hover:bg-slate-100 rounded-xl flex items-center justify-center transition-all group active:scale-90"
                >
                  <XMarkIcon className="w-6 h-6 text-slate-400 group-hover:text-slate-900 group-hover:rotate-90 transition-all duration-300" />
                </button>
              </div>
            </div>

            <div className="flex-1 min-h-0 p-6 bg-slate-50/30 relative flex flex-col">
              <div className="flex-1 bg-white rounded-[2rem] border border-slate-200 shadow-sm overflow-hidden flex flex-col">
                <div className="flex-1 overflow-auto custom-scrollbar">
                  <table className="min-w-full table-auto text-left border-collapse">
                    <thead className="sticky top-0 z-10 bg-slate-900">
                      <tr className="text-white font-black text-[10px] uppercase tracking-widest">
                        {Object.keys(processedData[0]).map(k => (
                          <th key={k} className={`px-8 py-6 border-r border-slate-800 last:border-0 whitespace-nowrap ${
                            ['相关性', '词分类', '投放建议', '命中词根'].includes(k) ? 'bg-slate-800' : ''
                          }`}>{k}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {processedData.slice((currentPage - 1) * pageSize, currentPage * pageSize).map((row, i) => (
                        <tr key={i} className="hover:bg-indigo-50/40 transition-colors">
                          {Object.entries(row).map(([k, v], j) => (
                            <td key={j} className={`px-8 py-4 text-[11px] border-r border-slate-50 last:border-0 whitespace-nowrap ${
                              k === '相关性' ? (
                                v === '高相关' ? 'text-emerald-600 font-black' : 
                                v === '低相关' ? 'text-amber-600 font-black' : 
                                v === '不相关' ? 'text-red-600 font-black' : 'text-slate-400 font-black'
                              ) :
                              k === '词分类' ? 'text-indigo-600 font-black' :
                              k === '投放建议' ? 'text-slate-900 font-black' :
                              k === '命中词根' ? 'text-slate-400 font-bold text-[10px]' :
                              'text-slate-700 font-medium'
                            }`}>
                              {String(v)}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                <div className="flex items-center justify-between px-12 py-6 bg-slate-50 border-t border-slate-100">
                  <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">
                    显示第 {(currentPage - 1) * pageSize + 1} - {Math.min(currentPage * pageSize, processedData.length)} 条记录，共 {processedData.length} 条
                  </p>
                  <div className="flex items-center space-x-3">
                    <button 
                      onClick={() => setCurrentPage(prev => Math.max(1, prev - 1))}
                      disabled={currentPage === 1}
                      className="w-10 h-10 rounded-xl bg-white border border-slate-200 flex items-center justify-center text-slate-400 hover:text-indigo-600 hover:border-indigo-100 disabled:opacity-30 transition-all"
                    >
                      <ChevronLeftIcon className="w-5 h-5" />
                    </button>
                    <span className="text-[10px] font-black text-slate-700 px-4">第 {currentPage} 页 / 共 {Math.ceil(processedData.length / pageSize)} 页</span>
                    <button 
                      onClick={() => setCurrentPage(prev => Math.min(Math.ceil(processedData.length / pageSize), prev + 1))}
                      disabled={currentPage === Math.ceil(processedData.length / pageSize)}
                      className="w-10 h-10 rounded-xl bg-white border border-slate-200 flex items-center justify-center text-slate-400 hover:text-indigo-600 hover:border-indigo-100 disabled:opacity-30 transition-all"
                    >
                      <ChevronRightIcon className="w-5 h-5" />
                    </button>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* 词频分析预览弹窗 */}
      {showWordFreqModal && wordFreqs.length > 0 && (
        <div className="fixed top-20 inset-x-0 bottom-0 z-50 flex items-center justify-center p-8 bg-white/5 backdrop-blur-xl animate-in fade-in duration-300">
          <div className="bg-white rounded-[3rem] w-full max-w-4xl h-[80vh] flex flex-col overflow-hidden shadow-[0_32px_64px_-12px_rgba(0,0,0,0.14)] border border-slate-100">
            <div className="px-12 py-6 border-b border-slate-100 flex items-center justify-between bg-white">
              <div>
                <h3 className="text-2xl font-black text-slate-800 tracking-tight uppercase italic">全量词频热度预览</h3>
                <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mt-1 flex items-center italic">
                  <span className="w-2 rounded-full bg-indigo-500 mr-2 animate-pulse" />
                  共计分析出 {wordFreqs.length} 个单词，每页显示 {pageSize} 条
                </p>
              </div>
              <div className="flex items-center space-x-4">
                <button 
                  onClick={downloadWordFreq}
                  className="px-6 py-2.5 bg-slate-900 text-white rounded-xl font-black text-[10px] uppercase tracking-widest hover:bg-slate-800 transition-all shadow-sm flex items-center active:scale-95"
                >
                  <DocumentArrowDownIcon className="w-4 h-4 mr-2" />
                  导出词频
                </button>
                <button 
                  onClick={() => setShowWordFreqModal(false)} 
                  className="w-10 h-10 bg-slate-50 hover:bg-slate-100 rounded-xl flex items-center justify-center transition-all group active:scale-90"
                >
                  <XMarkIcon className="w-6 h-6 text-slate-400 group-hover:text-slate-900 group-hover:rotate-90 transition-all duration-300" />
                </button>
              </div>
            </div>

            <div className="flex-1 min-h-0 p-6 bg-slate-50/30 relative flex flex-col">
              <div className="flex-1 bg-white rounded-[2rem] border border-slate-200 shadow-sm overflow-hidden flex flex-col">
                <div className="flex-1 overflow-auto custom-scrollbar">
                  <table className="min-w-full table-auto text-left border-collapse">
                    <thead className="sticky top-0 z-10 bg-slate-900">
                      <tr className="text-white font-black text-[10px] uppercase tracking-widest">
                        <th className="px-8 py-6 border-r border-slate-800 whitespace-nowrap">排名</th>
                        <th className="px-8 py-6 border-r border-slate-800 whitespace-nowrap">单词 (Word)</th>
                        <th className="px-8 py-6 border-r border-slate-800 whitespace-nowrap">出现频次</th>
                        <th className="px-8 py-6 whitespace-nowrap">占比 (Percentage)</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {wordFreqs.slice((wordFreqCurrentPage - 1) * pageSize, wordFreqCurrentPage * pageSize).map((wf, i) => (
                        <tr key={i} className="hover:bg-indigo-50/40 transition-colors">
                          <td className="px-8 py-4 text-[11px] font-black border-r border-slate-50 text-slate-400">#{(wordFreqCurrentPage - 1) * pageSize + i + 1}</td>
                          <td className="px-8 py-4 text-[11px] font-black border-r border-slate-50 text-slate-900">{wf.word}</td>
                          <td className="px-8 py-4 text-[11px] font-black border-r border-slate-50 text-indigo-600 tabular-nums">{wf.count.toLocaleString()}</td>
                          <td className="px-8 py-4">
                            <div className="flex items-center space-x-3">
                              <span className="text-[11px] font-bold text-slate-500 tabular-nums min-w-[45px]">{wf.percentage.toFixed(2)}%</span>
                              <div className="flex-1 h-1.5 bg-slate-100 rounded-full overflow-hidden">
                                <div 
                                  className="h-full bg-indigo-500 rounded-full" 
                                  style={{ width: `${Math.min(100, (wf.count / wordFreqs[0].count) * 100)}%` }} 
                                />
                              </div>
                            </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                <div className="flex items-center justify-between px-12 py-6 bg-slate-50 border-t border-slate-100">
                  <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">
                    显示第 {(wordFreqCurrentPage - 1) * pageSize + 1} - {Math.min(wordFreqCurrentPage * pageSize, wordFreqs.length)} 条，共 {wordFreqs.length} 条
                  </p>
                  <div className="flex items-center space-x-3">
                    <button 
                      onClick={() => setWordFreqCurrentPage(prev => Math.max(1, prev - 1))}
                      disabled={wordFreqCurrentPage === 1}
                      className="w-10 h-10 rounded-xl bg-white border border-slate-200 flex items-center justify-center text-slate-400 hover:text-indigo-600 hover:border-indigo-100 disabled:opacity-30 transition-all"
                    >
                      <ChevronLeftIcon className="w-5 h-5" />
                    </button>
                    <span className="text-[10px] font-black text-slate-700 px-4">第 {wordFreqCurrentPage} 页 / 共 {Math.ceil(wordFreqs.length / pageSize)} 页</span>
                    <button 
                      onClick={() => setWordFreqCurrentPage(prev => Math.min(Math.ceil(wordFreqs.length / pageSize), prev + 1))}
                      disabled={wordFreqCurrentPage === Math.ceil(wordFreqs.length / pageSize)}
                      className="w-10 h-10 rounded-xl bg-white border border-slate-200 flex items-center justify-center text-slate-400 hover:text-indigo-600 hover:border-indigo-100 disabled:opacity-30 transition-all"
                    >
                      <ChevronRightIcon className="w-5 h-5" />
                    </button>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* 添加新分类弹窗 */}
      {showAddCategoryModal && (
        <div className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-slate-900/40 backdrop-blur-sm animate-in fade-in duration-200">
          <div className="bg-white rounded-3xl w-full max-w-md p-8 shadow-2xl border border-slate-100 animate-in zoom-in-95 duration-200">
            <div className="flex items-center justify-between mb-6">
              <h3 className="text-lg font-black text-slate-800">添加自定义词库分类</h3>
              <button onClick={() => setShowAddCategoryModal(false)} className="text-slate-400 hover:text-slate-600 transition-colors">
                <XMarkIcon className="w-6 h-6" />
              </button>
            </div>
            <div className="space-y-4">
              <div className="space-y-2">
                <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">分类名称</label>
                <input 
                  autoFocus
                  value={newCategoryName}
                  onChange={e => setNewCategoryName(e.target.value)}
                  onKeyDown={e => e.key === 'Enter' && addNewCategory()}
                  placeholder="例如：风格、适用场景等..."
                  className="w-full bg-slate-50 border border-slate-100 rounded-2xl px-6 py-4 text-[11px] font-bold outline-none focus:ring-4 focus:ring-indigo-500/5 focus:border-indigo-500 transition-all"
                />
              </div>
              <div className="flex gap-3 pt-2">
                <button 
                  onClick={() => setShowAddCategoryModal(false)}
                  className="flex-1 px-6 py-4 rounded-2xl text-[11px] font-black uppercase tracking-widest text-slate-400 hover:bg-slate-50 transition-all"
                >
                  取消
                </button>
                <button 
                  onClick={addNewCategory}
                  disabled={!newCategoryName.trim()}
                  className="flex-1 px-6 py-4 bg-indigo-600 text-white rounded-2xl text-[11px] font-black uppercase tracking-widest hover:bg-indigo-700 transition-all shadow-lg shadow-indigo-100 disabled:opacity-50 disabled:shadow-none"
                >
                  确认添加
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
