
import React, { useState, useCallback, useRef } from 'react';
import * as XLSX from 'xlsx';
import { 
  CloudArrowUpIcon, 
  LinkIcon, 
  SparklesIcon, 
  CheckCircleIcon, 
  ExclamationTriangleIcon, 
  InformationCircleIcon,
  ArrowDownTrayIcon,
  EyeIcon,
  ArrowPathIcon,
  XMarkIcon,
  TableCellsIcon,
  MagnifyingGlassIcon,
  BeakerIcon,
  RocketLaunchIcon,
  TagIcon
} from '@heroicons/react/24/outline';
import { GoogleGenAI } from "@google/genai";

// Initialize the GoogleGenAI client using process.env.API_KEY directly.
const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });

interface ProductDNA {
  title: string;
  category: string;
  capacity: string[];
  materials: string[];
  audience: string[];
  scenarios: string[];
  coreBenefits: string[];
  conflicts: string[]; // 绝对冲突属性
}

export default function AnchorExpert() {
  const [url, setUrl] = useState('');
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [dna, setDna] = useState<ProductDNA | null>(null);
  
  const [rawRows, setRawRows] = useState<any[]>([]);
  const [keywordColumn, setKeywordColumn] = useState<string>('');
  const [availableColumns, setAvailableColumns] = useState<string[]>([]);
  const [showColumnSelector, setShowColumnSelector] = useState(false);
  const [fileInfo, setFileInfo] = useState<any>(null);
  
  const [isProcessing, setIsProcessing] = useState(false);
  const [results, setResults] = useState<{A: any[], B: any[], C: any[]} | null>(null);
  const [previewData, setPreviewData] = useState<any | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);

  // 辅助函数：安全地从模型响应中提取 JSON
  const extractJsonFromResponse = (text: string) => {
    try {
      const jsonMatch = text.match(/\{[\s\S]*\}/);
      if (jsonMatch) {
        return JSON.parse(jsonMatch[0]);
      }
      return null;
    } catch (e) {
      console.error("JSON parsing error:", e);
      return null;
    }
  };

  // 1. AI 深度解析锚点产品 DNA
  const analyzeProductDNA = async () => {
    if (!url) return;
    setIsAnalyzing(true);
    try {
      // 自动处理并精简 ASIN 为 URL
      let targetUrl = url.trim();
      const asinRegex = /([A-Z0-9]{10})/i;
      const asinMatch = targetUrl.match(asinRegex);
      if (asinMatch) {
        targetUrl = `https://www.amazon.com/dp/${asinMatch[1].toUpperCase()}`;
      }

      // 获取网页内容
      let pageContent = "";
      try {
        const readerResponse = await fetch(`https://r.jina.ai/${targetUrl}`);
        if (readerResponse.ok) {
          const readerText = await readerResponse.text();
          pageContent = readerText.substring(0, 8000);
        }
      } catch (e) {
        console.warn("Jina Reader error:", e);
      }

      const prompt = `你是一个极度专业且细致的产品数据分析师。
请针对以下输入内容（ASIN 或 URL 页面信息）进行深度拆解：
--- 内容开始 ---
${pageContent || "（仅根据 URL 推理）" + targetUrl}
--- 内容结束 ---

任务要求：
1. 【全量相关特征收集】：
   - 深入分析产品页面的标题、描述、卖点、评论关注点及图片传达的信息。
   - 提取产品的所有物理特征（材质、尺寸、颜色、重量、容量等）。
   - 提取产品的所有属性词（核心功能、技术参数、认证、工艺等）。
   - 提取产品的所有应用场景和目标受众。
   - 提取所有与该产品高度相关的细节特征词。

2. 【全量不相关词挖掘】：
   - 基于产品本身不具备的属性，反向推理并收集所有与之不相关的关键词特征。
   - 识别出该产品绝对不具备的功能、绝对不匹配的场景、绝对不属于的人群。
   - 识别出该产品在类目竞争中需要规避的、逻辑上冲突的所有干扰词。

请只输出纯 JSON 格式：
{
  "title": "完整产品名",
  "category": "核心品类词",
  "positive": ["收集到的所有材质词", "场景词", "受众词", "功能词", "规格词", "细节特征词"],
  "negative": ["挖掘出的所有逻辑不相关词", "冲突词", "至少20个主流竞品品牌", "干扰词"]
}
请只返回纯 JSON 内容，不要包含任何前导或后缀文本。`;

      const response = await ai.models.generateContent({
        model: "gemini-3-pro-preview",
        contents: prompt
      });
      
      const parsedDna = extractJsonFromResponse(response.text || '');
      if (parsedDna) {
        setDna(parsedDna);
      } else {
        throw new Error("Invalid AI response");
      }
    } catch (e) {
      alert("AI解析失败，请检查 URL 或 ASIN 后重试。");
    } finally {
      setIsAnalyzing(false);
    }
  };

  // 2. 关联度计算逻辑 (A/B/C)
  const runExpertClassification = () => {
    if (!dna || !rawRows.length || !keywordColumn) return;
    setIsProcessing(true);
    
    setTimeout(() => {
      const tableA: any[] = [];
      const tableB: any[] = [];
      const tableC: any[] = [];

      const posPatterns = [...(dna.positive || []), dna.category].filter(Boolean).map(s => s.toLowerCase());
      const negPatterns = (dna.negative || []).map(s => s.toLowerCase());

      rawRows.forEach(row => {
        const kw = String(row[keywordColumn] || '').toLowerCase();
        
        // Table B: 否定/冲突词 (挖掘出的不相关特征词)
        const hasConflict = negPatterns.some(p => kw.includes(p));
        if (hasConflict) {
          tableB.push(row);
        } else {
          // Table A: 高相关目标词 (匹配核心品类或全量收集的相关属性)
          const matchedPos = posPatterns.filter(p => kw.includes(p));
          if ((dna.category && kw.includes(dna.category.toLowerCase())) || matchedPos.length >= 1) {
            tableA.push({ ...row, "匹配DNA标签": matchedPos.join(' | ') || "核心类目匹配" });
          } else {
            // Table C: 剩余词
            tableC.push(row);
          }
        }
      });

      setResults({ A: tableA, B: tableB, C: tableC });
      setIsProcessing(false);
    }, 800);
  };

  const parseFile = (file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const workbook = XLSX.read(e.target?.result, { type: 'array' });
      const json: any[] = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], { defval: "" });
      setAvailableColumns(Object.keys(json[0]));
      setRawRows(json);
      setFileInfo({ name: file.name, count: json.length });
      const autoKey = Object.keys(json[0]).find(k => /keyword|关键词|搜索词/i.test(k));
      if (autoKey) setKeywordColumn(autoKey);
      else setShowColumnSelector(true);
    };
    reader.readAsArrayBuffer(file);
  };

  return (
    <div className="max-w-7xl mx-auto px-4 py-10 space-y-10 animate-in fade-in duration-500">
      {/* 头部装饰 */}
      <div className="flex items-center justify-between bg-white p-8 rounded-[2.5rem] shadow-sm border border-slate-200">
        <div className="flex items-center space-x-5">
          <div className="p-4 bg-indigo-600 rounded-2xl shadow-lg shadow-indigo-100">
            <BeakerIcon className="w-8 h-8 text-white" />
          </div>
          <div>
            <h2 className="text-3xl font-black text-slate-900 tracking-tight">产品锚点专家模式</h2>
            <p className="text-slate-400 font-medium">以单品 URL 为核心 DNA，自动分层关键词关联度</p>
          </div>
        </div>
        <button 
          onClick={runExpertClassification}
          disabled={!dna || !rawRows.length || isProcessing}
          className="px-10 py-4 bg-slate-900 text-white rounded-2xl font-black text-sm uppercase tracking-widest hover:bg-indigo-600 disabled:opacity-20 transition-all shadow-xl active:scale-95 flex items-center"
        >
          {isProcessing ? <ArrowPathIcon className="w-5 h-5 animate-spin mr-3" /> : <RocketLaunchIcon className="w-5 h-5 mr-3" />}
          执行专家分层计算
        </button>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
        {/* 第一部分：定义产品 DNA */}
        <section className="bg-white p-8 rounded-[2.5rem] border border-slate-200 shadow-sm flex flex-col">
          <div className="flex items-center space-x-3 mb-8">
            <div className="p-2 bg-indigo-50 rounded-xl text-indigo-600"><LinkIcon className="w-6 h-6" /></div>
            <h3 className="text-xl font-black">1. 采集产品锚点</h3>
          </div>
          
          <div className="space-y-6 flex-1">
            <div className="flex gap-4">
              <input 
                type="text" 
                value={url} 
                onChange={e => setUrl(e.target.value)}
                placeholder="粘贴 Amazon 产品详情页链接..."
                className="flex-1 px-6 py-4 bg-slate-50 border border-slate-200 rounded-2xl outline-none focus:ring-4 ring-indigo-500/10 transition-all font-medium"
              />
              <button 
                onClick={analyzeProductDNA}
                disabled={isAnalyzing || !url}
                className="px-8 bg-indigo-50 text-indigo-600 rounded-2xl font-black text-xs uppercase hover:bg-indigo-600 hover:text-white transition-all shadow-sm"
              >
                {isAnalyzing ? <ArrowPathIcon className="w-5 h-5 animate-spin" /> : 'AI 解析 DNA'}
              </button>
            </div>

            {dna ? (
              <div className="bg-slate-50 rounded-3xl p-8 border border-slate-100 animate-in slide-in-from-top-4">
                <div className="flex justify-between items-start mb-6">
                  <h4 className="text-xl font-black text-slate-800">{dna.title}</h4>
                  <span className="px-4 py-1.5 bg-indigo-600 text-white text-[10px] font-black uppercase rounded-full">{dna.category}</span>
                </div>
                <div className="grid grid-cols-2 gap-6">
                  <div className="space-y-4">
                    <div>
                      <p className="text-[10px] font-black text-indigo-400 uppercase tracking-widest mb-2">匹配特征 (Positive)</p>
                      <div className="flex flex-wrap gap-2">
                        {[...(dna.capacity || []), ...(dna.materials || []), ...(dna.audience || [])].map((t, i) => (
                          <span key={i} className="px-2 py-1 bg-white border border-indigo-100 rounded-lg text-xs font-bold text-indigo-600">{t}</span>
                        ))}
                      </div>
                    </div>
                  </div>
                  <div className="space-y-4">
                    <div>
                      <p className="text-[10px] font-black text-red-400 uppercase tracking-widest mb-2">冲突特征 (Negative)</p>
                      <div className="flex flex-wrap gap-2">
                        {(dna.conflicts || []).map((t, i) => (
                          <span key={i} className="px-2 py-1 bg-white border border-red-100 rounded-lg text-xs font-bold text-red-600">{t}</span>
                        ))}
                      </div>
                    </div>
                  </div>
                </div>
              </div>
            ) : (
              <div className="h-48 border-2 border-dashed border-slate-200 rounded-3xl flex flex-col items-center justify-center text-slate-300">
                <MagnifyingGlassIcon className="w-12 h-12 mb-2" />
                <p className="text-sm font-bold uppercase tracking-widest">等待解析 URL 属性...</p>
              </div>
            )}
          </div>
        </section>

        {/* 第二部分：数据源导入 */}
        <section className="bg-white p-8 rounded-[2.5rem] border border-slate-200 shadow-sm flex flex-col">
          <div className="flex items-center space-x-3 mb-8">
            <div className="p-2 bg-emerald-50 rounded-xl text-emerald-600"><CloudArrowUpIcon className="w-6 h-6" /></div>
            <h3 className="text-xl font-black">2. 导入卖家精灵原始表</h3>
          </div>
          
          <div 
            onClick={() => fileInputRef.current?.click()}
            className="flex-1 border-2 border-dashed border-slate-200 rounded-3xl flex flex-col items-center justify-center p-10 hover:bg-slate-50 transition-all cursor-pointer group"
          >
            <input type="file" ref={fileInputRef} hidden accept=".xlsx,.csv" onChange={e => parseFile(e.target.files?.[0]!)} />
            {fileInfo ? (
              <div className="text-center">
                <CheckCircleIcon className="w-16 h-16 text-emerald-500 mx-auto" />
                <p className="text-lg font-black mt-4 text-slate-800">{fileInfo.name}</p>
                <p className="text-xs font-bold text-slate-400 uppercase tracking-widest mt-1">{fileInfo.count} 条关键词记录</p>
                <div className="mt-4 px-4 py-2 bg-white rounded-xl border inline-block text-[10px] font-black text-indigo-600 uppercase tracking-widest">列：{keywordColumn}</div>
              </div>
            ) : (
              <div className="text-center opacity-30 group-hover:opacity-100 transition-opacity">
                <CloudArrowUpIcon className="w-16 h-16 mx-auto mb-4" />
                <p className="text-sm font-black uppercase tracking-widest">点击上传 Excel/CSV 文件</p>
              </div>
            )}
          </div>
        </section>
      </div>

      {/* 第三部分：分类结果 */}
      {results && (
        <section className="space-y-6 animate-in slide-in-from-bottom-8 duration-700">
          <div className="flex items-center space-x-3 mb-4">
            <div className="w-1.5 h-6 bg-slate-900 rounded-full"></div>
            <h3 className="text-2xl font-black tracking-tight text-slate-800">关联度分层报告</h3>
          </div>
          <div className="grid grid-cols-1 md:grid-cols-3 gap-8">
            {/* Table A */}
            <div className="bg-white p-10 rounded-[2.5rem] border-l-[12px] border-l-indigo-600 shadow-sm relative overflow-hidden hover:shadow-2xl transition-all group">
              <div className="flex justify-between items-start mb-8">
                <div>
                  <h4 className="text-xl font-black text-slate-900">表格 A</h4>
                  <p className="text-xs text-indigo-500 font-bold uppercase tracking-widest mt-1">目标关键词表</p>
                </div>
                <div className="text-5xl font-black text-slate-900 tracking-tighter">{results.A.length}</div>
              </div>
              <p className="text-sm text-slate-500 leading-relaxed mb-8">高度相关词。命中品类、材质、容量或受众等核心 DNA 属性。</p>
              <div className="grid grid-cols-2 gap-4">
                <button onClick={() => setPreviewData({name: '表格 A：目标词', data: results.A})} className="py-3.5 bg-slate-50 rounded-2xl text-[10px] font-black uppercase tracking-widest hover:bg-slate-200 transition-all">预览</button>
                <button className="py-3.5 bg-indigo-600 text-white rounded-2xl text-[10px] font-black uppercase tracking-widest shadow-lg shadow-indigo-100 hover:bg-indigo-700 transition-all">导出</button>
              </div>
            </div>

            {/* Table B */}
            <div className="bg-white p-10 rounded-[2.5rem] border-l-[12px] border-l-red-500 shadow-sm relative overflow-hidden hover:shadow-2xl transition-all group">
              <div className="flex justify-between items-start mb-8">
                <div>
                  <h4 className="text-xl font-black text-slate-900">表格 B</h4>
                  <p className="text-xs text-red-500 font-bold uppercase tracking-widest mt-1">否定词库</p>
                </div>
                <div className="text-5xl font-black text-slate-900 tracking-tighter">{results.B.length}</div>
              </div>
              <p className="text-sm text-slate-500 leading-relaxed mb-8">属性冲突词。例如容量不符、材质相悖或完全无关的品类词。</p>
              <div className="grid grid-cols-2 gap-4">
                <button onClick={() => setPreviewData({name: '表格 B：否定词', data: results.B})} className="py-3.5 bg-slate-50 rounded-2xl text-[10px] font-black uppercase tracking-widest hover:bg-slate-200 transition-all">预览</button>
                <button className="py-3.5 bg-red-600 text-white rounded-2xl text-[10px] font-black uppercase tracking-widest shadow-lg shadow-red-100 hover:bg-red-700 transition-all">导出</button>
              </div>
            </div>

            {/* Table C */}
            <div className="bg-white p-10 rounded-[2.5rem] border-l-[12px] border-l-amber-500 shadow-sm relative overflow-hidden hover:shadow-2xl transition-all group">
              <div className="flex justify-between items-start mb-8">
                <div>
                  <h4 className="text-xl font-black text-slate-900">表格 C</h4>
                  <p className="text-xs text-amber-500 font-bold uppercase tracking-widest mt-1">剩余数据</p>
                </div>
                <div className="text-5xl font-black text-slate-900 tracking-tighter">{results.C.length}</div>
              </div>
              <p className="text-sm text-slate-500 leading-relaxed mb-8">弱相关词。流量宽泛或长尾延伸词，需进一步人工观察或待投。</p>
              <div className="grid grid-cols-2 gap-4">
                <button onClick={() => setPreviewData({name: '表格 C：剩余词', data: results.C})} className="py-3.5 bg-slate-50 rounded-2xl text-[10px] font-black uppercase tracking-widest hover:bg-slate-200 transition-all">预览</button>
                <button className="py-3.5 bg-amber-500 text-white rounded-2xl text-[10px] font-black uppercase tracking-widest shadow-lg shadow-amber-100 hover:bg-amber-600 transition-all">导出</button>
              </div>
            </div>
          </div>
        </section>
      )}

      {/* 全局预览模态框 */}
      {previewData && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-8 bg-slate-900/80 backdrop-blur-md animate-in fade-in duration-300">
          <div className="bg-white rounded-[3rem] w-full max-w-7xl h-[85vh] flex flex-col overflow-hidden shadow-2xl border border-white/20">
            <div className="px-12 py-10 border-b border-slate-100 flex items-center justify-between shrink-0 bg-slate-50/50">
              <div>
                <h3 className="text-3xl font-black text-slate-900">{previewData.name} - 关联度预览</h3>
                <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mt-2">已基于产品 DNA 属性自动分层 | 显示前 100 条</p>
              </div>
              <button onClick={() => setPreviewData(null)} className="p-4 hover:bg-slate-200 rounded-full transition-all group">
                <XMarkIcon className="w-10 h-10 text-slate-400 group-hover:rotate-90 transition-transform duration-300 group-hover:text-slate-900" />
              </button>
            </div>
            <div className="flex-1 overflow-auto p-12 bg-slate-50/20 custom-scrollbar">
              <div className="bg-white rounded-[2.5rem] border border-slate-200 shadow-sm overflow-hidden">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="bg-slate-900 text-white">
                      {Object.keys(previewData.data[0] || {}).map(k => <th key={k} className="px-10 py-6 text-[10px] font-black uppercase tracking-widest border-r border-slate-800 last:border-0">{k}</th>)}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {previewData.data.slice(0, 100).map((row: any, i: number) => (
                      <tr key={i} className="hover:bg-indigo-50/30 transition-colors">
                        {Object.entries(row).map(([k, v], j) => (
                          <td key={j} className={`px-10 py-5 text-xs font-medium border-r border-slate-50 last:border-0 ${k === '匹配DNA标签' ? 'text-indigo-600 font-bold bg-indigo-50/10' : 'text-slate-600'}`}>{String(v)}</td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        </div>
      )}

      {showColumnSelector && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-sm p-4 animate-in fade-in duration-200">
          <div className="bg-white rounded-[2.5rem] p-12 max-w-md w-full shadow-2xl animate-in zoom-in-95 duration-300 border border-slate-100">
            <div className="flex items-center space-x-3 mb-10">
              <TableCellsIcon className="w-8 h-8 text-indigo-600" />
              <h3 className="text-2xl font-black">指定关键词所在列</h3>
            </div>
            <div className="grid grid-cols-1 gap-3 max-h-80 overflow-y-auto pr-3 custom-scrollbar">
              {availableColumns.map(c => (
                <button 
                  key={c} 
                  onClick={() => { setKeywordColumn(c); setShowColumnSelector(false); }} 
                  className={`px-6 py-5 rounded-2xl border-2 text-left font-bold text-sm transition-all flex items-center justify-between group ${
                    keywordColumn === c ? 'bg-indigo-50 border-indigo-600 text-indigo-700' : 'hover:bg-slate-50 border-slate-200 hover:border-indigo-200'
                  }`}
                >
                  <span className="truncate">{c}</span>
                  {keywordColumn === c && <CheckCircleIcon className="w-6 h-6 text-indigo-600" />}
                </button>
              ))}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
