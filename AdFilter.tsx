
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
  ChevronDownIcon,
  ChevronLeftIcon,
  ChevronRightIcon,
  EyeIcon,
  ChartBarIcon,
  NoSymbolIcon
} from '@heroicons/react/24/outline';

interface AdDataRow {
  [key: string]: any;
}

interface FilterConfig {
  id: string;
  field: string;
  operator: 'greater' | 'less' | 'equal' | 'custom' | 'include';
  value: string;
  customValue?: string;
  fieldType: 'number' | 'string';
}

// 移除 METRICS 常量，改为动态获取
const OPERATORS = [
  { id: 'greater', label: '大于' },
  { id: 'less', label: '小于' },
  { id: 'equal', label: '等于' },
  { id: 'include', label: '包含' }, // 新增文本操作符
  { id: 'custom', label: '自定义' },
];

// 复制 App.tsx 中的通用属性规则，仅保留六大分类
const STATIC_CATEGORY_RULES: Record<string, string[]> = {
  材质: ["stainless steel", "metal", "glass", "plastic", "titanium", "iron", "steel", "silicone", "bpa free", "ceramic"],
  场景: ["school", "office", "travel", "sport", "gym", "hiking", "camping", "bike", "cup holder", "car", "home", "kitchen", "indoor"],
  人群: ["kids", "toddler", "baby", "infant", "newborn", "children", "boy", "girl", "men", "women", "adults", "teen", "teenager"],
  功能: ["insulated", "thermos", "leak proof", "spill proof", "vacuum", "keep hot", "keep cold", "double walled", "heat proof", "thermal"],
  容量: ["oz", "ml", "ounce", "ounces", "large", "small", "big", "mini", "xl", "xxl", "tiny", "huge", "giant", "gallon", "liter"],
  颜色: ["black", "white", "grey", "gray", "silver", "navy", "blue", "red", "green", "pink", "purple", "rose gold", "mint", "teal", "pattern", "marble", "floral", "rainbow", "ombre", "gradient", "matte", "gold", "yellow", "orange"]
};

const INITIAL_TOP_BRANDS = [
  "Amazon Basics", "asobu", "Bambaw", "BJPKPK", "Brita", "Bubba", "CamelBak", "Chill Oasis", "COKTIK", "Contigo", 
  "Coolflask", "DLOCCOLD", "DUTHINGS", "DYSANKY", "Elemental", "Ello", "ENCOOL", "Exllena", "FAIVHSO", "Fanhaw", 
  "Fijinhom", "Fimibuke", "FMYWZS", "FYJHLQZZ", "Gatorade", "han's bottle", "HASLE OUTFITTERS", "HOLOHOLO", 
  "Hydrapeak", "HYDRO CELL", "Hydro Flask", "HYDROWION", "IRON °FLASK", "Ice Shaker", "Kerilyn", "KEWIXY", 
  "KiKiiPaNa", "Klean Kanteen", "Konokyo", "LARQ", "LeafLife", "LET'S WANDER", "LifeStraw", "Lzznom", "Meoky", 
  "MILTON", "Nexus Elite", "OLDLEY", "Owala", "PARACITY", "POWCAN", "Pure Zen Tea", "RHONGE", "SANDJEST", 
  "Simple Modern", "Simply Modern", "Sidagar", "sodastream", "SpongeBob SquarePants", "STANLEY", "S'well", "Swigina", "Takeya", 
  "Thermoflask", "THERMOS", "WATERH", "WATERSY", "YEBTS Life", "YETI", "Zak Designs", "Zojirushi", "ZULU", "Cirkul", "Coldest"
];

// 【搜索意图与流量性质识别词库】
const INTENT_CATEGORY_WORDS = ["bottle", "tumbler", "cup", "flask", "mug", "jar", "canteen", "shaker", "thermos", "jug", "glass"];
const GARBAGE_TRAFFIC_WORDS = ["cheap", "free", "used", "refurbished", "clearance", "sale", "bulk", "wholesale", "fake", "second hand", "discount", "low price"];
const GIFT_INTENT_WORDS = ["gift", "present", "birthday", "christmas", "holiday", "anniversary", "stocking stuffer"];
const ABSOLUTE_CATEGORY_INTERCEPT = ["lid", "straw", "handle", "boot", "sleeve", "bag", "carrier", "holder", "brush", "replacement", "parts", "accessories", "sticker", "decal", "ice cube tray", "filter"];

export default function AdFilter() {
  const [fileData, setFileData] = useState<AdDataRow[]>([]);
  const [columns, setColumns] = useState<string[]>([]);
  const [columnTypes, setColumnTypes] = useState<Record<string, { type: 'number' | 'string'; unit?: '%' | '$' }>>({}); // 新增列类型状态
  const [productColumn, setProductColumn] = useState<string>('');
  const [keywordColumn, setKeywordColumn] = useState<string>('');
  const [selectedProducts, setSelectedProducts] = useState<string[]>([]);
  const [negativeKeywords, setNegativeKeywords] = useState<string[]>([]);
  const [negativeInput, setNegativeInput] = useState('');
  const [productSearch, setProductSearch] = useState('');
  const [fieldSearchTerm, setFieldSearchTerm] = useState(''); // 新增字段搜索状态
  const [isDragging, setIsDragging] = useState(false);
  const [isUploading, setIsUploading] = useState(false);
  const [fileInfo, setFileInfo] = useState<{ name: string; size: number } | null>(null);
  const [error, setError] = useState<string | null>(null);
  
  const [activeFilters, setActiveFilters] = useState<FilterConfig[]>([]);
  const [filteredData, setFilteredData] = useState<AdDataRow[]>([]);
  const [showPreviewModal, setShowPreviewModal] = useState(false);
  const [currentPage, setCurrentPage] = useState(1);
  const pageSize = 50;

  useEffect(() => {
    if (showPreviewModal) {
      document.body.style.overflow = 'hidden';
    } else {
      document.body.style.overflow = 'unset';
    }
    return () => {
      document.body.style.overflow = 'unset';
    };
  }, [showPreviewModal]);
  
  const fileInputRef = useRef<HTMLInputElement>(null);

  // 标签生成逻辑（简化版，仅六大分类）
  const checkBrandFuzzyMatch = (kw: string, brands: string[]): string | null => {
    if (!kw) return null;
    const cleanKw = kw.toLowerCase().replace(/[^a-z0-9]/g, '');
    for (const brand of brands) {
      if (!brand) continue;
      const cleanBrand = brand.toLowerCase().replace(/[^a-z0-9]/g, '');
      if (kw.toLowerCase().includes(brand.toLowerCase()) || cleanKw.includes(cleanBrand)) {
        return brand;
      }
    }
    return null;
  };

  const generateTags = (keyword: string): string => {
    const kw = keyword.toLowerCase().trim();
    const matchedTags: string[] = [];

    // 1. 品牌
    if (checkBrandFuzzyMatch(kw, INITIAL_TOP_BRANDS)) matchedTags.push("品牌");

    // 2. 材质、场景、人群、功能、容量、颜色
    const checkCats = ["材质", "场景", "人群", "功能", "容量", "颜色"];
    checkCats.forEach(cat => {
      const rules = STATIC_CATEGORY_RULES[cat];
      if (rules.some(p => p && kw.includes(p.toLowerCase()))) {
        matchedTags.push(cat);
      }
    });

    return matchedTags.length > 0 ? matchedTags.join("+") : "属性匹配";
  };

  // 新增：识别搜索意图
  const getSearchIntent = (keyword: string): string => {
    const kw = keyword.toLowerCase().trim();
    if (checkBrandFuzzyMatch(kw, INITIAL_TOP_BRANDS)) return "竞品意图";
    const isGift = GIFT_INTENT_WORDS.some(w => kw.includes(w));
    const isScenario = [...STATIC_CATEGORY_RULES.场景, ...STATIC_CATEGORY_RULES.人群, ...STATIC_CATEGORY_RULES.颜色].some(w => kw.includes(w));
    if (isGift || isScenario) return "礼品/场景意图";
    const hasCategoryWord = INTENT_CATEGORY_WORDS.some(w => kw.includes(w));
    const hasSpecificAttr = [...STATIC_CATEGORY_RULES.材质, ...STATIC_CATEGORY_RULES.功能, ...STATIC_CATEGORY_RULES.容量].some(w => kw.includes(w));
    if (hasCategoryWord && hasSpecificAttr) return "精准意图";
    if (hasCategoryWord) return "类目意图";
    return "宽泛意图";
  };

  // 新增：识别流量性质
  const getTrafficQuality = (keyword: string, isExcluded: boolean): string => {
    const kw = keyword.toLowerCase().trim();
    if (isExcluded) {
      if (checkBrandFuzzyMatch(kw, INITIAL_TOP_BRANDS)) return "品牌截流";
      if (GARBAGE_TRAFFIC_WORDS.some(w => kw.includes(w))) return "垃圾流量";
      if (ABSOLUTE_CATEGORY_INTERCEPT.some(w => kw.includes(w))) return "无关类目";
      return "属性冲突";
    }
    const hasCategoryWord = INTENT_CATEGORY_WORDS.some(w => kw.includes(w));
    const hasAttr = [...STATIC_CATEGORY_RULES.材质, ...STATIC_CATEGORY_RULES.功能, ...STATIC_CATEGORY_RULES.容量, ...STATIC_CATEGORY_RULES.场景, ...STATIC_CATEGORY_RULES.人群].some(w => kw.includes(w));
    if (hasCategoryWord) return "弱相关核心词";
    if (hasAttr) return "长尾修饰词";
    return "高频噪音";
  };

  // 1. 文档上传与校验
  const handleFileUpload = (file: File) => {
    setError(null);
    const validTypes = ['.xlsx', '.xls', '.csv'];
    const extension = file.name.substring(file.name.lastIndexOf('.')).toLowerCase();
    
    if (!validTypes.includes(extension)) {
      setError('仅支持 .xlsx, .xls, .csv 格式的文件');
      return;
    }

    if (file.size > 50 * 1024 * 1024) {
      setError('文件大小不能超过 50MB');
      return;
    }

    setIsUploading(true);
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const json = XLSX.utils.sheet_to_json(worksheet, { raw: false }) as AdDataRow[];

        if (json.length === 0) {
          setError('文件内容为空');
          setIsUploading(false);
          return;
        }

        setFileData(json);
        const cols = Object.keys(json[0]);
        setColumns(cols);

        // 自动识别列类型
        const types: Record<string, { type: 'number' | 'string'; unit?: '%' | '$' }> = {};
        cols.forEach(col => {
          // 检查前10行非空数据来判断类型
          const sampleValues = json.slice(0, 10)
            .map(row => row[col])
            .filter(val => val !== undefined && val !== null && val !== '');
          
          if (sampleValues.length === 0) {
            types[col] = { type: 'string' };
            return;
          }

          let hasPercent = false;
          let hasCurrency = false;

          const isNumeric = sampleValues.every(val => {
            const strVal = String(val).trim();
            if (strVal.includes('%')) hasPercent = true;
            if (strVal.includes('$')) hasCurrency = true;
            
            const cleanVal = strVal.replace(/[$,%]/g, '').replace(/^[A-Z]{1,3}/, '').trim();
            return cleanVal !== '' && !isNaN(Number(cleanVal));
          });

          if (isNumeric) {
            types[col] = { 
              type: 'number', 
              unit: hasPercent ? '%' : (hasCurrency ? '$' : undefined) 
            };
          } else {
            types[col] = { type: 'string' };
          }
        });
        setColumnTypes(types);

        setFileInfo({ name: file.name, size: file.size });
        
        // 自动识别产品列
        const prodCol = cols.find(c => 
          c.toLowerCase().includes('产品') || 
          c.toLowerCase().includes('product') || 
          c.toLowerCase().includes('sku') ||
          c.toLowerCase().includes('asin')
        );
        if (prodCol) setProductColumn(prodCol);

        // 自动识别关键词列 (参考 App.tsx 逻辑)
        const autoKey = cols.find(k => /keyword|关键词|搜索词|search term|query/i.test(k));
        if (autoKey) setKeywordColumn(autoKey);
        
      } catch (err) {
        setError('文件解析失败，请检查文件格式');
      } finally {
        setIsUploading(false);
      }
    };
    reader.onerror = () => {
      setError('文件读取失败');
      setIsUploading(false);
    };
    reader.readAsArrayBuffer(file);
  };

  const onDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleFileUpload(e.dataTransfer.files[0]);
    }
  };

  // 2. 产品筛选逻辑
  useEffect(() => {
    setSelectedProducts([]);
  }, [productColumn]);

  const availableProducts = React.useMemo(() => {
    if (!productColumn || !fileData.length) return [];
    return Array.from(new Set(fileData.map(row => String(row[productColumn] || '')).filter(Boolean))).sort();
  }, [fileData, productColumn]);

  const filteredProducts = availableProducts.filter(p => 
    p.toLowerCase().includes(productSearch.toLowerCase())
  );

  // 3. 广告指标筛选逻辑
  const addFilter = (columnName: string) => {
    if (activeFilters.find(f => f.field === columnName)) return;
    const fieldInfo = columnTypes[columnName] || { type: 'string' };
    const fieldType = fieldInfo.type;
    setActiveFilters([...activeFilters, { 
      id: Math.random().toString(36).substr(2, 9),
      field: columnName,
      operator: fieldType === 'number' ? 'greater' : 'include',
      value: '',
      fieldType
    }]);
  };

  const removeFilter = (id: string) => {
    setActiveFilters(activeFilters.filter(f => f.id !== id));
  };

  const updateFilter = (id: string, updates: Partial<FilterConfig>) => {
    setActiveFilters(activeFilters.map(f => f.id === id ? { ...f, ...updates } : f));
  };

  // 实时执行筛选逻辑
  useEffect(() => {
    if (!fileData.length) {
      setFilteredData([]);
      return;
    }

    let results = [...fileData];

    // 产品名筛选
    if (selectedProducts.length > 0 && productColumn) {
      results = results.filter(row => selectedProducts.includes(String(row[productColumn])));
    }

    // 排除词库筛选
    if (negativeKeywords.length > 0 && keywordColumn) {
      results = results.filter(row => {
        const kwVal = String(row[keywordColumn] || '').toLowerCase();
        return !negativeKeywords.some(neg => kwVal.includes(neg.toLowerCase()));
      });
    }

    // 指标筛选
    activeFilters.forEach(filter => {
      const colName = filter.field;
      if (!columns.includes(colName)) return;

      if (filter.fieldType === 'number') {
        let threshold = parseFloat(filter.value);
        if (isNaN(threshold) && filter.operator !== 'custom') return;

        // 如果是百分比字段，输入 5 应该被视为 0.05
        const fieldInfo = columnTypes[colName];
        if (fieldInfo?.unit === '%') {
          threshold = threshold / 100;
        }

        results = results.filter(row => {
          const rawVal = row[colName];
          const rawStr = String(rawVal);
          // 移除所有非数字字符（保留小数点和负号），处理 US$13.82 这种情况
          let val = parseFloat(rawStr.replace(/[$,]/g, '').replace(/^[A-Z]{1,3}/, '').trim());
          if (rawStr.includes('%')) {
            val = val / 100;
          }
          
          if (isNaN(val)) return false;

          switch (filter.operator) {
            case 'greater': return val > threshold;
            case 'less': return val < threshold;
            case 'equal': return val === threshold;
            case 'custom': 
              return String(rawVal).includes(filter.value);
            default: return true;
          }
        });
      } else {
        // 文本筛选
        const filterVal = String(filter.value).toLowerCase();
        if (!filterVal && filter.operator !== 'custom') return;

        results = results.filter(row => {
          const val = String(row[colName] || '').toLowerCase();
          switch (filter.operator) {
            case 'include': return val.includes(filterVal);
            case 'equal': return val === filterVal;
            case 'custom':
              return val.includes(filterVal);
            default: return true;
          }
        });
      }
    });

    // 注入标签属性和搜索意图
    const dataWithTags = results.map(row => {
      const kw = String(row[keywordColumn] || '');
      return {
        ...row,
        '标签属性': generateTags(kw),
        '搜索意图': getSearchIntent(kw)
      };
    });
    
    setFilteredData(dataWithTags);
    setCurrentPage(1);
  }, [fileData, activeFilters, selectedProducts, productColumn, columns, negativeKeywords, keywordColumn]);

  const displayColumns = React.useMemo(() => {
    if (!columns.includes(keywordColumn)) return columns;
    const cols = [...columns];
    const kwIdx = cols.indexOf(keywordColumn);
    
    // 按顺序插入新列
    if (!cols.includes('标签属性')) {
      cols.splice(kwIdx + 1, 0, '标签属性');
    }
    if (!cols.includes('搜索意图')) {
      cols.splice(kwIdx + 2, 0, '搜索意图');
    }
    return cols;
  }, [columns, keywordColumn]);

  const totalPages = Math.ceil(filteredData.length / pageSize);
  const paginatedData = filteredData.slice((currentPage - 1) * pageSize, currentPage * pageSize);

  // 4. 下载功能
  const downloadResults = () => {
    if (filteredData.length === 0) return;

    try {
      const ws = XLSX.utils.json_to_sheet(filteredData);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "筛选结果");
      
      const date = new Date().toISOString().split('T')[0].replace(/-/g, '');
      let productKw = '全部产品';
      if (selectedProducts.length > 0) {
        productKw = selectedProducts[0];
        if (selectedProducts.length > 1) {
          productKw += `_等${selectedProducts.length}个产品`;
        }
      }
      const fileName = `广告筛选结果_${date}_${productKw}.xlsx`;
      
      XLSX.writeFile(wb, fileName);
    } catch (err) {
      alert('下载失败，请重试');
    }
  };

  return (
    <div className="space-y-10 animate-in fade-in duration-700 pb-20">
      <style>{`
        .custom-scrollbar::-webkit-scrollbar {
          width: 4px;
        }
        .custom-scrollbar::-webkit-scrollbar-track {
          background: rgba(255, 255, 255, 0.05);
          border-radius: 10px;
        }
        .custom-scrollbar::-webkit-scrollbar-thumb {
          background: rgba(99, 102, 241, 0.2);
          border-radius: 10px;
        }
        .custom-scrollbar::-webkit-scrollbar-thumb:hover {
          background: rgba(99, 102, 241, 0.4);
        }
        /* 移除数字输入框的箭头 */
        input[type="number"]::-webkit-inner-spin-button,
        input[type="number"]::-webkit-outer-spin-button {
          -webkit-appearance: none;
          margin: 0;
        }
        input[type="number"] {
          -moz-appearance: textfield;
        }
      `}</style>
      {/* 顶部标题 */}
      <div className="flex items-center justify-between">
        <div className="flex items-center space-x-5">
          <div className="w-12 h-12 bg-indigo-50 text-indigo-600 rounded-2xl flex items-center justify-center shadow-sm shadow-indigo-100/50">
            <FunnelIcon className="w-6 h-6" />
          </div>
          <div>
            <h2 className="text-2xl font-black tracking-tight text-slate-800 uppercase">广告数据高级筛选</h2>
            <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mt-1">多维指标组合 · 实时数据预览 · 规范化导出</p>
          </div>
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-12 gap-10">
        {/* 左侧：配置区域 */}
        <div className="lg:col-span-4 space-y-8">
          {/* 1. 文档上传 */}
          <section className="bg-white rounded-[2.5rem] p-8 border border-slate-100 shadow-sm space-y-6">
            <div className="flex items-center space-x-3">
              <CloudArrowUpIcon className="w-5 h-5 text-indigo-600" />
              <h3 className="font-black text-xs uppercase tracking-widest text-slate-800">文档上传</h3>
            </div>

            <div 
              onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
              onDragLeave={() => setIsDragging(false)}
              onDrop={onDrop}
              onClick={() => !isUploading && fileInputRef.current?.click()}
              className={`relative h-40 border-2 border-dashed rounded-[2rem] flex flex-col items-center justify-center space-y-3 transition-all cursor-pointer group overflow-hidden ${
                isDragging ? 'border-indigo-500 bg-indigo-50/50' : 
                isUploading ? 'border-slate-200 bg-slate-50 cursor-wait' : 
                fileInfo ? 'border-emerald-200 bg-emerald-50/10' : 'border-slate-200 hover:border-indigo-300 hover:bg-slate-50/50'
              }`}
            >
              <input 
                type="file" 
                ref={fileInputRef} 
                onChange={(e) => e.target.files?.[0] && handleFileUpload(e.target.files[0])}
                className="hidden" 
                accept=".xlsx,.xls,.csv"
              />
              
              {isUploading ? (
                <div className="text-center space-y-3 px-4">
                  <ArrowPathIcon className="w-10 h-10 text-indigo-500 animate-spin mx-auto" />
                  <div className="space-y-1">
                    <p className="text-xs font-black text-slate-600">正在解析文件...</p>
                    <p className="text-[10px] text-indigo-500 font-bold animate-pulse">大文件解析较慢，请耐心等待</p>
                  </div>
                </div>
              ) : fileInfo ? (
                <>
                  <div className="w-12 h-12 bg-emerald-100 text-emerald-600 rounded-xl flex items-center justify-center">
                    <CheckCircleIcon className="w-6 h-6" />
                  </div>
                  <div className="text-center px-4">
                    <p className="text-xs font-black text-slate-800 truncate max-w-[200px]">{fileInfo.name}</p>
                    <p className="text-[10px] text-slate-400 mt-1 uppercase font-bold tracking-widest">{(fileInfo.size / 1024 / 1024).toFixed(2)} MB · 已就绪</p>
                  </div>
                </>
              ) : (
                <>
                  <div className="w-12 h-12 bg-slate-100 text-slate-400 rounded-xl flex items-center justify-center group-hover:bg-indigo-100 group-hover:text-indigo-600 transition-colors">
                    <CloudArrowUpIcon className="w-6 h-6" />
                  </div>
                  <div>
                    <p className="text-xs font-black text-slate-600">点击或拖拽文件至此</p>
                    <p className="text-[10px] text-slate-400 mt-1">支持 .xlsx, .xls, .csv (最大 50MB)</p>
                  </div>
                </>
              )}
            </div>
            
            {error && (
              <div className="flex items-center space-x-2 text-red-500 bg-red-50 p-4 rounded-xl">
                <ExclamationTriangleIcon className="w-4 h-4 shrink-0" />
                <p className="text-[10px] font-bold uppercase">{error}</p>
              </div>
            )}
          </section>

          {/* 2. 产品筛选 */}
          <section className="bg-white rounded-[2.5rem] p-8 border border-slate-100 shadow-sm space-y-6">
              <div className="flex items-center justify-between">
                <div className="flex items-center space-x-3">
                  <TableCellsIcon className="w-5 h-5 text-indigo-600" />
                  <h3 className="font-black text-xs uppercase tracking-widest text-slate-800">产品筛选</h3>
                </div>
                {columns.length > 0 && (
                  <select 
                    value={productColumn}
                    onChange={(e) => setProductColumn(e.target.value)}
                    className="px-3 py-1 bg-indigo-50 text-indigo-600 rounded-lg text-[10px] font-black outline-none border-none cursor-pointer hover:bg-indigo-100 transition-colors"
                  >
                    <option value="">选择产品列</option>
                    {columns.map(c => (
                      <option key={c} value={c}>{c}</option>
                    ))}
                  </select>
                )}
              </div>

            <div className="space-y-4">
              <div className="relative">
                <MagnifyingGlassIcon className="w-4 h-4 text-slate-400 absolute left-4 top-1/2 -translate-y-1/2" />
                <input 
                  type="text"
                  placeholder="搜索产品名称..."
                  value={productSearch}
                  onChange={(e) => setProductSearch(e.target.value)}
                  disabled={!fileData.length}
                  className="w-full pl-11 pr-4 py-3 bg-slate-50 border border-slate-100 rounded-xl text-xs font-bold outline-none focus:bg-white focus:border-indigo-300 transition-all disabled:opacity-50"
                />
              </div>

              <div className="max-h-[200px] overflow-y-auto custom-scrollbar border border-slate-50 rounded-xl p-2 space-y-1">
                {filteredProducts.length > 0 ? (
                  filteredProducts.map(prod => (
                    <label key={prod} className="flex items-center space-x-3 p-2 hover:bg-slate-50 rounded-lg cursor-pointer transition-colors">
                      <input 
                        type="checkbox"
                        checked={selectedProducts.includes(prod)}
                        onChange={(e) => {
                          if (e.target.checked) setSelectedProducts([...selectedProducts, prod]);
                          else setSelectedProducts(selectedProducts.filter(p => p !== prod));
                        }}
                        className="w-4 h-4 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                      />
                      <span className="text-[11px] font-bold text-slate-600 truncate">{prod}</span>
                    </label>
                  ))
                ) : (
                  <p className="text-[10px] text-slate-400 text-center py-4">{fileData.length ? '未找到匹配产品' : '请先上传文件'}</p>
                )}
              </div>
            </div>
          </section>

          {/* 3. 排除词库 */}
          <section className="bg-white rounded-[2.5rem] p-8 border border-slate-100 shadow-sm space-y-6">
            <div className="flex items-center justify-between">
              <div className="flex items-center space-x-3">
                <NoSymbolIcon className="w-5 h-5 text-red-500" />
                <h3 className="font-black text-xs uppercase tracking-widest text-slate-800">排除词库</h3>
              </div>
              {columns.length > 0 && (
                <select 
                  value={keywordColumn}
                  onChange={(e) => setKeywordColumn(e.target.value)}
                  className="px-3 py-1 bg-red-50 text-red-600 rounded-lg text-[10px] font-black outline-none border-none cursor-pointer hover:bg-red-100 transition-colors"
                >
                  <option value="">选择关键词列</option>
                  {columns.map(c => (
                    <option key={c} value={c}>{c}</option>
                  ))}
                </select>
              )}
            </div>

            <div className="space-y-4">
              <div className="flex gap-2">
                <input 
                  type="text"
                  placeholder="输入排除词 (回车添加)..."
                  value={negativeInput}
                  onChange={(e) => setNegativeInput(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' && negativeInput.trim()) {
                      if (!negativeKeywords.includes(negativeInput.trim())) {
                        setNegativeKeywords([...negativeKeywords, negativeInput.trim()]);
                      }
                      setNegativeInput('');
                    }
                  }}
                  disabled={!fileData.length}
                  className="flex-1 px-4 py-3 bg-slate-50 border border-slate-100 rounded-xl text-xs font-bold outline-none focus:bg-white focus:border-red-300 transition-all disabled:opacity-50"
                />
                <button 
                  onClick={() => {
                    if (negativeInput.trim() && !negativeKeywords.includes(negativeInput.trim())) {
                      setNegativeKeywords([...negativeKeywords, negativeInput.trim()]);
                      setNegativeInput('');
                    }
                  }}
                  disabled={!fileData.length || !negativeInput.trim()}
                  className="px-4 bg-slate-900 text-white rounded-xl text-[10px] font-black uppercase tracking-widest hover:bg-slate-800 transition-all disabled:opacity-20"
                >
                  添加
                </button>
              </div>

              <div className="flex flex-wrap gap-2 min-h-[40px] max-h-[120px] overflow-y-auto custom-scrollbar border border-slate-50 rounded-xl p-2">
                {negativeKeywords.length > 0 ? (
                  negativeKeywords.map(kw => (
                    <span key={kw} className="px-3 py-1.5 bg-red-50 text-red-600 rounded-lg text-[10px] font-black flex items-center group">
                      {kw}
                      <button 
                        onClick={() => setNegativeKeywords(negativeKeywords.filter(k => k !== kw))}
                        className="ml-2 text-red-300 hover:text-red-600 transition-colors"
                      >
                        <XMarkIcon className="w-3 h-3" />
                      </button>
                    </span>
                  ))
                ) : (
                  <p className="text-[10px] text-slate-300 text-center py-2 w-full italic">暂无排除词</p>
                )}
              </div>
            </div>
          </section>
        </div>

        {/* 右侧：指标配置与预览 */}
        <div className="lg:col-span-8 space-y-8">
          {/* 3. 广告指标筛选配置 */}
          <section className="bg-slate-900 rounded-[2.5rem] p-8 border border-slate-800 shadow-xl shadow-slate-900/20 space-y-8 relative overflow-hidden">
            <div className="absolute top-0 right-0 w-64 h-64 bg-indigo-500/10 rounded-full blur-3xl -mr-32 -mt-32" />
            <div className="absolute bottom-0 left-0 w-40 h-40 bg-indigo-500/10 rounded-full blur-2xl -ml-20 -mb-20" />

            <div className="relative z-10 flex items-center justify-between">
              <div className="flex items-center space-x-3">
                <AdjustmentsHorizontalIcon className="w-5 h-5 text-indigo-400" />
                <div className="space-y-1">
                  <h3 className="font-black text-xs uppercase tracking-widest text-white">广告指标筛选配置</h3>
                  <p className="text-[10px] text-slate-400 font-bold">支持数字（大于/小于）与文本（包含/等于）筛选</p>
                </div>
              </div>
            </div>

            {/* 指标选择区域 */}
            <div className="relative z-10 space-y-4">
              <div className="flex items-center gap-3">
                <div className="flex-1 relative group">
                  <MagnifyingGlassIcon className="absolute left-3 top-1/2 -translate-y-1/2 w-4 h-4 text-slate-500 group-focus-within:text-indigo-400 transition-colors" />
                  <input 
                    type="text"
                    placeholder="搜索并添加筛选字段..."
                    value={fieldSearchTerm}
                    onChange={(e) => setFieldSearchTerm(e.target.value)}
                    className="w-full bg-white/5 border border-white/10 rounded-xl pl-10 pr-4 py-2.5 text-xs font-bold text-white placeholder-slate-600 outline-none focus:border-indigo-500/50 focus:bg-white/10 transition-all"
                  />
                  {fieldSearchTerm && (
                    <button 
                      onClick={() => setFieldSearchTerm('')}
                      className="absolute right-3 top-1/2 -translate-y-1/2 text-slate-500 hover:text-white"
                    >
                      <XMarkIcon className="w-4 h-4" />
                    </button>
                  )}
                </div>
              </div>

              {columns.length > 0 ? (
                <div className="max-h-40 overflow-y-auto pr-2 custom-scrollbar grid grid-cols-2 sm:grid-cols-3 gap-2">
                  {columns
                    .filter(col => col.toLowerCase().includes(fieldSearchTerm.toLowerCase()))
                    .map(col => (
                      <button
                        key={col}
                        onClick={() => {
                          addFilter(col);
                          setFieldSearchTerm('');
                        }}
                        className={`group flex items-center justify-between px-3 py-2 rounded-xl text-[10px] font-bold transition-all border ${
                          activeFilters.some(f => f.field === col)
                            ? 'bg-indigo-500 text-white border-indigo-500 shadow-lg shadow-indigo-500/30'
                            : 'bg-white/5 text-slate-400 border-white/5 hover:bg-white/10 hover:text-indigo-300 hover:border-indigo-500/30'
                        }`}
                      >
                        <span className="truncate mr-2" title={col}>{col}</span>
                        <span className={`shrink-0 px-1.5 py-0.5 rounded text-[8px] uppercase ${
                          activeFilters.some(f => f.field === col)
                            ? 'bg-white/20 text-white'
                            : 'bg-white/5 text-slate-500 group-hover:text-indigo-300'
                        }`}>
                          {columnTypes[col]?.type === 'number' ? 'NUM' : 'TXT'}
                        </span>
                      </button>
                    ))
                  }
                </div>
              ) : (
                <div className="py-6 text-center border-2 border-dashed border-white/5 rounded-2xl">
                  <p className="text-[10px] text-slate-500 font-bold italic">请先上传数据文件以启用筛选功能</p>
                </div>
              )}
            </div>

            {/* 已添加的筛选器列表 */}
            <div className="relative z-10 space-y-3">
              {activeFilters.map((filter, idx) => (
                <div 
                  key={filter.id}
                  className="bg-white/5 border border-white/5 rounded-2xl p-4 flex items-center gap-4 animate-in slide-in-from-left-4 duration-300 group hover:bg-white/10 hover:border-white/10 transition-all"
                  style={{ animationDelay: `${idx * 50}ms` }}
                >
                  <button 
                    onClick={() => removeFilter(filter.id)}
                    className="w-6 h-6 rounded-full bg-white/5 flex items-center justify-center text-slate-500 hover:bg-red-500/20 hover:text-red-400 transition-colors shrink-0"
                  >
                    <XMarkIcon className="w-3.5 h-3.5" />
                  </button>

                  <div className="flex-1 grid grid-cols-12 gap-3 items-center">
                    {/* 字段名 */}
                    <div className="col-span-4">
                      <p className="text-[10px] font-black text-indigo-300 truncate" title={filter.field}>
                        {filter.field}
                      </p>
                      <p className="text-[8px] font-bold text-slate-500 uppercase mt-0.5">
                        {filter.fieldType === 'number' ? '数字指标' : '文本内容'}
                      </p>
                    </div>

                    {/* 操作符选择 */}
                    <div className="col-span-3">
                      <select 
                        value={filter.operator}
                        onChange={(e) => updateFilter(filter.id, { operator: e.target.value as any })}
                        className="w-full bg-black/20 border border-white/10 rounded-lg px-2 py-1.5 text-[10px] font-bold text-slate-300 outline-none focus:border-indigo-500/50 appearance-none cursor-pointer"
                      >
                        {OPERATORS
                          .filter(op => {
                            if (op.id === 'custom') return true;
                            if (filter.fieldType === 'number') {
                              return ['greater', 'less', 'equal'].includes(op.id);
                            } else {
                              return ['include', 'equal'].includes(op.id);
                            }
                          })
                          .map(op => (
                            <option key={op.id} value={op.id} className="bg-slate-800">{op.label}</option>
                          ))
                        }
                      </select>
                    </div>
                    
                    {/* 值输入 */}
                    <div className="col-span-5 relative group/input">
                      <input 
                        type={filter.fieldType === 'number' && filter.operator !== 'custom' ? "number" : "text"}
                        placeholder={
                          filter.operator === 'custom' ? '自定义逻辑' : 
                          filter.fieldType === 'number' ? '输入数值' : '输入文本'
                        }
                        value={filter.value}
                        onChange={(e) => updateFilter(filter.id, { value: e.target.value })}
                        onWheel={(e) => e.currentTarget.blur()}
                        className={`w-full bg-black/20 border border-white/10 rounded-lg py-1.5 text-[10px] font-bold text-white placeholder-slate-600 outline-none focus:border-indigo-500/50 focus:bg-black/30 transition-all ${
                          columnTypes[filter.field]?.unit ? 'pl-3 pr-8' : 'px-3'
                        }`}
                      />
                      {columnTypes[filter.field]?.unit && (
                        <div className="absolute right-3 top-1/2 -translate-y-1/2 text-indigo-400 font-black text-[10px] pointer-events-none opacity-60 group-focus-within/input:opacity-100 transition-opacity">
                          {columnTypes[filter.field].unit}
                        </div>
                      )}
                    </div>
                  </div>
                </div>
              ))}
              
              {activeFilters.length === 0 && (
                <div className="border-2 border-dashed border-white/5 rounded-2xl py-8 flex flex-col items-center justify-center space-y-3">
                  <FunnelIcon className="w-8 h-8 text-white/10" />
                  <p className="text-[10px] font-black text-white/20 uppercase tracking-widest">点击上方字段添加筛选条件</p>
                </div>
              )}
            </div>
          </section>

            {/* 4. 筛选结果看板 */}
          <section className="bg-white rounded-[2.5rem] p-8 border border-slate-100 shadow-sm min-h-[400px] flex flex-col relative overflow-hidden group">
            {/* 装饰背景 */}
            <div className="absolute top-0 right-0 w-48 h-48 bg-slate-50 rounded-full -mr-24 -mt-24 transition-colors group-hover:bg-indigo-50/50" />
            
            <div className="relative z-10 flex flex-col h-full flex-1">
              <div className="flex items-center justify-between mb-8">
                <div className="flex items-center space-x-4">
                  <div className="w-10 h-10 bg-slate-900 text-white rounded-xl flex items-center justify-center shadow-lg shadow-slate-200">
                    <ChartBarIcon className="w-5 h-5" />
                  </div>
                  <div>
                    <h3 className="text-lg font-black text-slate-800 tracking-tight uppercase italic">筛选结果看板</h3>
                    <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mt-0.5">实时计算筛选后的数据集状态</p>
                  </div>
                </div>
              </div>

              {filteredData.length > 0 ? (
                <div className="flex-1 flex flex-col items-center justify-center space-y-8">
                  <div className="text-center">
                    <p className="text-[10px] font-black text-slate-400 uppercase tracking-[0.3em] mb-2">符合条件的数据总量</p>
                    <div className="text-7xl font-black text-slate-900 tracking-tighter tabular-nums animate-in zoom-in duration-500">
                      {filteredData.length.toLocaleString()}
                    </div>
                  </div>

                  <div className="flex items-center space-x-4">
                    <button 
                      onClick={() => setShowPreviewModal(true)}
                      className="px-10 py-4 bg-indigo-600 text-white rounded-2xl font-black text-[10px] uppercase tracking-widest hover:bg-indigo-700 transition-all shadow-xl shadow-indigo-100 flex items-center active:scale-95 group"
                    >
                      <EyeIcon className="w-4 h-4 mr-2.5 group-hover:scale-110 transition-transform" />
                      立即预览数据
                    </button>
                    
                    <button 
                      onClick={downloadResults}
                      className="px-10 py-4 bg-slate-900 text-white rounded-2xl font-black text-[10px] uppercase tracking-widest hover:bg-slate-800 transition-all shadow-xl shadow-slate-100 flex items-center active:scale-95"
                    >
                      <DocumentArrowDownIcon className="w-4 h-4 mr-2.5" />
                      导出结果集
                    </button>
                  </div>
                </div>
              ) : (
                <div className="flex-1 flex flex-col items-center justify-center space-y-6">
                  <div className="w-24 h-24 bg-slate-50 rounded-[3rem] flex items-center justify-center text-slate-200">
                    <NoSymbolIcon className="w-12 h-12" />
                  </div>
                  <div className="text-center">
                    <p className="text-base font-black text-slate-400 uppercase tracking-widest">无符合条件数据</p>
                    <p className="text-[10px] text-slate-300 mt-2">请调整左侧的文档或筛选参数</p>
                  </div>
                </div>
              )}
            </div>
          </section>
        </div>
      </div>

      {/* 预览模态框 */}
      {showPreviewModal && filteredData.length > 0 && (
        <div className="fixed top-20 inset-x-0 bottom-0 z-50 flex items-center justify-center p-8 bg-white/5 backdrop-blur-xl animate-in fade-in duration-300">
          <div className="bg-white rounded-[3rem] w-full max-w-7xl h-[90vh] flex flex-col overflow-hidden shadow-[0_32px_64px_-12px_rgba(0,0,0,0.14)] border border-slate-100">
            {/* 模态框头部 */}
            <div className="px-12 py-6 border-b border-slate-100 flex items-center justify-between bg-white">
              <div>
                <h3 className="text-2xl font-black text-slate-800 tracking-tight uppercase italic">广告筛选结果预览</h3>
                <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mt-1 flex items-center italic">
                  <span className="w-2 rounded-full bg-indigo-500 mr-2 animate-pulse" />
                  当前已选中 {selectedProducts.length || '全部'} 个产品，匹配 {filteredData.length} 条广告记录
                </p>
              </div>
              
              <div className="flex items-center space-x-4">
                <button 
                  onClick={downloadResults}
                  className="px-6 py-2.5 bg-slate-900 text-white rounded-xl font-black text-[10px] uppercase tracking-widest hover:bg-slate-800 transition-all shadow-sm flex items-center active:scale-95"
                >
                  <DocumentArrowDownIcon className="w-4 h-4 mr-2" />
                  下载结果
                </button>
                <button 
                  onClick={() => setShowPreviewModal(false)} 
                  className="w-10 h-10 bg-slate-50 hover:bg-slate-100 rounded-xl flex items-center justify-center transition-all group active:scale-90"
                >
                  <XMarkIcon className="w-6 h-6 text-slate-400 group-hover:text-slate-900 group-hover:rotate-90 transition-all duration-300" />
                </button>
              </div>
            </div>

            {/* 模态框主体：表格区域 */}
            <div className="flex-1 min-h-0 p-6 bg-slate-50/30 relative flex flex-col">
              <div className="flex-1 bg-white rounded-[2rem] border border-slate-200 shadow-sm overflow-hidden flex flex-col">
                <div className="flex-1 overflow-auto custom-scrollbar">
                  <table className="min-w-full table-auto text-left border-collapse">
                    <thead className="sticky top-0 z-10 bg-slate-900">
                      <tr>
                        {displayColumns.map(col => (
                          <th key={col} className="px-10 py-6 border-r border-slate-800 last:border-0 whitespace-nowrap text-[10px] font-black text-white/70 uppercase tracking-widest">
                            {col}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {paginatedData.map((row, i) => (
                        <tr key={i} className="hover:bg-indigo-50/40 transition-colors">
                          {displayColumns.map(col => (
                            <td key={col} className={`px-10 py-5 text-[11px] font-medium border-r border-slate-50 last:border-0 whitespace-nowrap ${
                              col === '标签属性' ? 'text-indigo-600 font-black' : 
                              col === '搜索意图' ? 'text-emerald-600 font-black' : 
                              'text-slate-700'
                            }`}>
                              {String(row[col] || '-')}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                {/* 分页控制 */}
                <div className="flex items-center justify-between px-12 py-6 bg-slate-50 border-t border-slate-100">
                  <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">
                    显示第 {(currentPage - 1) * pageSize + 1} - {Math.min(currentPage * pageSize, filteredData.length)} 条记录，共 {filteredData.length} 条
                  </p>
                  
                  <div className="flex items-center space-x-3">
                    <button 
                      onClick={() => setCurrentPage(prev => Math.max(1, prev - 1))}
                      disabled={currentPage === 1}
                      className="w-10 h-10 bg-white shadow-sm hover:bg-slate-100 rounded-xl flex items-center justify-center transition-all disabled:opacity-20 text-slate-600 active:scale-90"
                    >
                      <ChevronLeftIcon className="w-5 h-5" />
                    </button>
                    
                    <div className="flex items-center bg-white rounded-xl px-6 py-2.5 border border-slate-100 shadow-sm">
                      <span className="text-[10px] font-black text-indigo-600 tracking-widest">{currentPage}</span>
                      <span className="mx-3 text-[10px] font-black text-slate-300">/</span>
                      <span className="text-[10px] font-black text-slate-400 tracking-widest">{totalPages}</span>
                    </div>

                    <button 
                      onClick={() => setCurrentPage(prev => Math.min(totalPages, prev + 1))}
                      disabled={currentPage === totalPages}
                      className="w-10 h-10 bg-white shadow-sm hover:bg-slate-100 rounded-xl flex items-center justify-center transition-all disabled:opacity-20 text-slate-600 active:scale-90"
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
    </div>
  );
}
