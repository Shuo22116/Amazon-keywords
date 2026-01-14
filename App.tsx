
import React, { useState, useCallback, useRef, useEffect } from 'react';
import * as XLSX from 'xlsx';
import { 
  PlusIcon, 
  TrashIcon, 
  CheckCircleIcon,
  Cog6ToothIcon,
  ArrowDownTrayIcon,
  CloudArrowUpIcon,
  ArrowPathIcon,
  TableCellsIcon,
  InformationCircleIcon,
  ExclamationTriangleIcon,
  XMarkIcon,
  EyeIcon,
  CommandLineIcon,
  DocumentDuplicateIcon,
  SparklesIcon,
  RocketLaunchIcon,
  TagIcon,
  BeakerIcon,
  ShieldCheckIcon,
  FireIcon,
  NoSymbolIcon,
  AdjustmentsHorizontalIcon,
  LinkIcon,
  ChatBubbleLeftRightIcon,
  ChartBarIcon,
  DocumentArrowDownIcon,
  ChevronLeftIcon,
  ChevronRightIcon
} from '@heroicons/react/24/outline';
import { DEFAULT_CONFIG } from './constants';
import { AppConfig, WordBank } from './types';
import AdFilter from './AdFilter';
import ABAInsight from './ABAInsight';

// 获取环境变量
const PROXY_URL = import.meta.env.VITE_PROXY_URL || 'http://localhost:3001';
const AI_MODEL = import.meta.env.VITE_AI_MODEL || 'ByteDance-Seed/Seed-OSS-36B-Instruct';

// 扩展后的竞品品牌库 (不区分大小写，增加 coldest, cirkul 等)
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

// 图案/装饰/IP 冲突拦截库 (针对 minecraft 等非本品装饰词)
const DECORATION_IP_CONFLICTS = [
  "minecraft", "disney", "marvel", "star wars", "pokemon", "flowers", "pattern", "glitter", "stickers", "sticker", "decal", "charms", "decoration", "decor", "customized", "personalized", "engraved"
];

// 通用属性定义
const STATIC_CATEGORY_RULES: Record<string, string[]> = {
  材质: ["stainless steel", "metal", "glass", "plastic", "titanium", "iron", "steel", "silicone", "bpa free", "ceramic"],
  场景: ["school", "office", "travel", "sport", "gym", "hiking", "camping", "bike", "cup holder", "car", "home", "kitchen", "indoor"],
  人群: ["kids", "toddler", "baby", "infant", "newborn", "children", "boy", "girl", "men", "women", "adults", "teen", "teenager"],
  功能: ["insulated", "thermos", "leak proof", "spill proof", "vacuum", "keep hot", "keep cold", "double walled", "heat proof", "thermal"],
  容量: ["oz", "ml", "ounce", "ounces", "large", "small", "big", "mini", "xl", "xxl", "tiny", "huge", "giant", "gallon", "liter"],
  颜色: ["black", "white", "grey", "gray", "silver", "navy", "blue", "red", "green", "pink", "purple", "rose gold", "mint", "teal", "pattern", "marble", "floral", "rainbow", "ombre", "gradient", "matte", "gold", "yellow", "orange"]
};

// 细分属性规则：对应六大一级属性的小类细分
const DETAILED_SUB_CATEGORY_RULES: Record<string, Record<string, string[]>> = {
  人群: {
    男士: ["men", "man", "male", "gentleman", "father", "dad", "husband"],
    女士: ["women", "woman", "female", "lady", "mother", "mom", "wife"],
    青少年: ["teen", "teenager", "youth", "middle school", "high school"],
    儿童: ["kids", "child", "children", "toddler", "baby", "infant", "newborn", "boy", "girl", "school"],
  },
  场景: {
    居家: ["home", "kitchen", "bedroom", "living room", "table", "indoor", "daily"],
    办公: ["office", "work", "desk", "business", "meeting", "professional"],
    户外: ["outdoor", "sport", "gym", "hiking", "camping", "climbing", "running", "beach", "cycling"],
    出行: ["travel", "trip", "car", "bike", "cup holder", "commute", "vacation", "airplane"],
  },
  容量: {
    "64": ["64oz", "64 oz", "64 ounce", "64 ounces", "64-oz"],
    "40": ["40oz", "40 oz", "40 ounce", "40 ounces", "40-oz"],
    "32": ["32oz", "32 oz", "32 ounce", "32 ounces", "32-oz"],
    "30": ["30oz", "30 oz", "30 ounce", "30 ounces", "30-oz"],
    "24": ["24oz", "24 oz", "24 ounce", "24 ounces", "24-oz"],
    "20": ["20oz", "20 oz", "20 ounce", "20 ounces", "20-oz"],
    "16": ["16oz", "16 oz", "16 ounce", "16 ounces", "16-oz"],
    "12": ["12oz", "12 oz", "12 ounce", "12 ounces", "12-oz"],
    "8": ["8oz", "8 oz", "8 ounce", "8 ounces", "8-oz"],
  },
  材质: {
    不锈钢: ["stainless steel", "metal", "iron", "steel", "stainless"],
    塑料: ["plastic", "bpa free", "tritan", "pp", "silicone"],
    玻璃: ["glass", "borosilicate"],
  },
  功能: {
    保温: ["insulated", "vacuum", "double walled", "keep hot", "keep cold"],
    隔热: ["thermos", "heat proof", "thermal"],
    防漏: ["leak proof", "spill proof", "leakproof", "spillproof"],
  },
  颜色: {
    基础纯色: ["black", "white", "grey", "gray", "silver", "navy", "blue", "red", "green", "yellow", "orange", "brown"],
    流行色系: ["pink", "rose gold", "mint", "teal", "lavender", "beige", "cream", "pastel", "turquoise", "coral", "olive", "maroon"],
    个性图案: ["pattern", "marble", "floral", "leopard", "rainbow", "ombre", "gradient", "glitter", "stickers", "sticker", "decal", "galaxy", "camouflage", "camo"],
    其他颜色: ["gold", "copper", "bronze", "neon", "metallic", "matte", "glossy"],
  }
};

// 【绝对拦截】配件与无关品类词根
const ABSOLUTE_CATEGORY_INTERCEPT = [
  "lid", "straw", "handle", "boot", "sleeve", "bag", "carrier", "holder", "brush", "replacement", "parts", "accessories", "sticker", "decal", "ice cube tray", "filter"
];

// 【搜索意图与流量性质识别词库】
const INTENT_CATEGORY_WORDS = ["bottle", "tumbler", "cup", "flask", "mug", "jar", "canteen", "shaker", "thermos", "jug", "glass"];
const GARBAGE_TRAFFIC_WORDS = ["cheap", "free", "used", "refurbished", "clearance", "sale", "bulk", "wholesale", "fake", "second hand", "discount", "low price"];
const GIFT_INTENT_WORDS = ["gift", "present", "birthday", "christmas", "holiday", "anniversary", "stocking stuffer"];
const CATEGORY_B_BLACKLIST = [
  "bag", "carrier", "sleeve", "boot", "accessory", "accessories", 
  "paracord", "handle replacement", "lid replacement", "cleaning brush",
  "protective", "cleaning", "magnetic", "kit", "parts"
];

interface DNAProfile {
  title: string;
  brand: string;
  style: string; // Plain, Patterned, etc.
  allCapacities: string[]; // 页面上所有存在的规格
  positive: {
    brand: string[];
    material: string[];
    scenario: string[];
    audience: string[];
    function: string[];
    capacity: string[];
  };
  negative: {
    conflicts: string[]; 
    competitors: string[]; 
    categoryBlacklist: string[];
  };
  reasoning: string; // AI 的分析日志
}

const ResultCard: React.FC<{
  res: any;
  isSmall?: boolean;
  setPreviewData: (data: any) => void;
  handleDownload: (name: string, data: any[]) => void;
}> = ({ res, isSmall, setPreviewData, handleDownload }) => {
  return (
    <div className={`group bg-white rounded-[2rem] border border-slate-100 shadow-[0_10px_30px_rgba(0,0,0,0.02)] hover:shadow-[0_20px_50px_rgba(0,0,0,0.06)] transition-all duration-500 flex flex-col ${isSmall ? 'p-6 h-[220px]' : 'p-8 h-[280px]'}`}>
      <div className="text-center">
        <p className={`${isSmall ? 'text-[10px]' : 'text-xs'} font-bold text-slate-400 uppercase tracking-widest truncate`}>{res.name}</p>
      </div>
      
      <div className="flex-1 flex items-center justify-center">
        <span className={`${isSmall ? 'text-4xl' : 'text-5xl'} font-black text-slate-900 tracking-tighter tabular-nums`}>
          {res.count.toLocaleString()}
        </span>
      </div>

      <div className={`grid grid-cols-2 gap-3 ${isSmall ? 'mt-4' : 'mt-6'}`}>
        <button 
          onClick={() => setPreviewData(res)} 
          className={`${isSmall ? 'py-2.5' : 'py-4'} bg-slate-50 text-slate-500 rounded-xl font-black text-[9px] uppercase tracking-widest hover:bg-slate-100 hover:text-slate-700 transition-all flex items-center justify-center group/btn active:scale-95`}
        >
          <EyeIcon className={`${isSmall ? 'w-3 h-3' : 'w-4 h-4'} mr-1.5`} /> 
          预览
        </button>
        <button 
          onClick={() => handleDownload(res.name, res.data)}
          disabled={res.count === 0}
          className={`${isSmall ? 'py-2.5' : 'py-4'} text-white rounded-xl font-black text-[9px] uppercase tracking-widest shadow-lg transition-all flex items-center justify-center space-x-1 disabled:opacity-20 active:scale-95 ${
            res.color === 'red' ? 'bg-red-500 hover:bg-red-600 shadow-red-100' : 
            res.color === 'amber' ? 'bg-amber-500 hover:bg-amber-600 shadow-amber-100' :
            'bg-indigo-600 hover:bg-indigo-700 shadow-indigo-100'
          }`}
        >
          <ArrowDownTrayIcon className={`${isSmall ? 'w-3 h-3' : 'w-4 h-4'}`} />
          <span>下载</span>
        </button>
      </div>
    </div>
  );
};

export default function App() {
  const [activeTab, setActiveTab] = useState<'keywords' | 'ad-filter' | 'aba-insight'>('keywords');
  const [indicatorStyle, setIndicatorStyle] = useState({ left: 6, width: 104 });
  const keywordsRef = useRef<HTMLButtonElement>(null);
  const adFilterRef = useRef<HTMLButtonElement>(null);
  const abaInsightRef = useRef<HTMLButtonElement>(null);

  useEffect(() => {
    const updateIndicator = () => {
      const refs = {
        keywords: keywordsRef.current,
        'ad-filter': adFilterRef.current,
        'aba-insight': abaInsightRef.current
      };
      const activeRef = refs[activeTab];
      if (activeRef) {
        setIndicatorStyle({
          left: activeRef.offsetLeft,
          width: activeRef.offsetWidth
        });
      }
    };
    
    updateIndicator();
    window.addEventListener('resize', updateIndicator);
    return () => window.removeEventListener('resize', updateIndicator);
  }, [activeTab]);

  const [myBrand, setMyBrand] = useState('mollcity');
  const [url, setUrl] = useState('');
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [dnaProfile, setDnaProfile] = useState<DNAProfile | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  
  const [config, setConfig] = useState<AppConfig>({
    ...DEFAULT_CONFIG,
    wordBanks: [
      // 包含逻辑
      { id: 'inc-1', name: '分群品牌', keywords: ['mollcity'], type: 'include' },
      { id: 'inc-2', name: '人群', keywords: [], type: 'include' },
      { id: 'inc-3', name: '场景', keywords: [], type: 'include' },
      { id: 'inc-4', name: '容量', keywords: [], type: 'include' },
      { id: 'inc-5', name: '材质', keywords: [], type: 'include' },
      { id: 'inc-6', name: '功能', keywords: [], type: 'include' },
      { id: 'inc-7', name: '颜色', keywords: [], type: 'include' },
      // 排除逻辑
      { id: 'exc-1', name: '分群品牌', keywords: INITIAL_TOP_BRANDS, type: 'exclude' },
      { id: 'exc-2', name: '人群', keywords: [], type: 'exclude' },
      { id: 'exc-3', name: '场景', keywords: [], type: 'exclude' },
      { id: 'exc-4', name: '容量', keywords: [], type: 'exclude' },
      { id: 'exc-5', name: '材质', keywords: [], type: 'exclude' },
      { id: 'exc-6', name: '功能', keywords: [], type: 'exclude' },
      { id: 'exc-7', name: '颜色', keywords: [], type: 'exclude' },
      // 保留原有的核心逻辑库（可选，但用户说“默认添加”，我把原有的合并到新分类中或保留）
      { id: 'decor-conflicts', name: '装饰/IP/图案拦截', keywords: DECORATION_IP_CONFLICTS, type: 'exclude' },
      { id: 'category-conflicts', name: '配件/无关品类屏蔽', keywords: CATEGORY_B_BLACKLIST, type: 'exclude' },
      { id: 'logic-conflicts', name: '规格/人群/属性冲突库', keywords: ['used', 'cheap'], type: 'exclude' }
    ]
  });
  
  const [logicTab, setLogicTab] = useState<'include' | 'exclude'>('include');
  const [rawRows, setRawRows] = useState<any[]>([]);
  const [keywordColumn, setKeywordColumn] = useState<string>('');
  const [filterColumn, setFilterColumn] = useState<string>('');
  const [filterValue, setFilterValue] = useState<string>('');
  const [availableColumns, setAvailableColumns] = useState<string[]>([]);
  const [showColumnSelector, setShowColumnSelector] = useState(false);
  const [selectorType, setSelectorType] = useState<'keyword' | 'filter'>('keyword');
  const [fileInfo, setFileInfo] = useState<any>(null);
  const [isUploading, setIsUploading] = useState(false);
  const [isProcessing, setIsProcessing] = useState(false);
  const [results, setResults] = useState<any[]>([]);
  const [previewData, setPreviewData] = useState<any | null>(null);
  const [previewCurrentPage, setPreviewCurrentPage] = useState(1);
  const previewPageSize = 50;

  useEffect(() => {
    if (previewData) {
      document.body.style.overflow = 'hidden';
    } else {
      document.body.style.overflow = 'unset';
    }
    return () => {
      document.body.style.overflow = 'unset';
    };
  }, [previewData]);

  const addLog = (msg: string) => {
    console.log(`[LOG] ${msg}`);
  };

  const fileInputRef = useRef<HTMLInputElement>(null);

  const addNewBank = () => {
    const newId = `custom-${Date.now()}`;
    const newBank: WordBank = {
      id: newId,
      name: logicTab === 'include' ? '新建包含库' : '新建排除库',
      keywords: [],
      type: logicTab
    };
    setConfig(prev => ({
      ...prev,
      wordBanks: [...prev.wordBanks, newBank]
    }));
  };

  const extractJson = (text: string) => {
    try {
      // 1. 尝试匹配 Markdown 代码块中的 JSON
      const codeBlockMatch = text.match(/```(?:json)?\s*([\s\S]*?)\s*```/);
      let jsonStr = codeBlockMatch ? codeBlockMatch[1] : text;

      // 2. 如果没在代码块里，或者解析失败，尝试匹配最外层的 { ... }
      if (!codeBlockMatch || !jsonStr.trim().startsWith('{')) {
        const braceMatch = jsonStr.match(/\{[\s\S]*\}/);
        if (braceMatch) {
          jsonStr = braceMatch[0];
        }
      }

      // 3. 深度清理
      let cleanedJson = jsonStr
        .replace(/\/\/.*/g, '') // 移除单行注释
        .replace(/\/\*[\s\S]*?\*\//g, '') // 移除多行注释
        .replace(/,\s*([\]}])/g, '$1') // 移除尾随逗号
        .trim();

      // 4. 尝试解析
      try {
        return JSON.parse(cleanedJson);
      } catch (e) {
        // 如果解析失败，尝试处理常见的 JSON 错误（如字符串内包含未转义的引号）
        // 这是一个比较激进的尝试，主要针对 AI 经常在 reasoning 字段里写大量包含引号的中文
        console.warn("标准 JSON 解析失败，尝试容错处理...");
        
        // 尝试修复一些明显的控制字符
        cleanedJson = cleanedJson.replace(/[\u0000-\u001F\u007F-\u009F]/g, "");
        
        return JSON.parse(cleanedJson);
      }
    } catch (error) {
      console.error("JSON 解析最终失败，原始文本:", text);
      console.error("解析错误详情:", error);
      return null;
    }
  };

  const handleDownload = (name: string, data: any[]) => {
    try {
      const ws = XLSX.utils.json_to_sheet(data);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "AuditResults");
      XLSX.writeFile(wb, `${name.replace(/\s+/g, '_')}_${new Date().getTime()}.xlsx`);
    } catch (error) {
      console.error("Download failed:", error);
      alert("下载失败，请重试");
    }
  };

  // 强化版匹配：完全忽略大小写、去空格、去非字母数字干扰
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

  // 生成六大分类标签：品牌、材质、场景、人群、功能、容量
  const generateTags = (keyword: string, isDetailed: boolean = false, priorityCat?: string): string => {
    const kw = keyword.toLowerCase().trim();
    const matchedTagsMap: Map<string, string> = new Map();

    // 内部工具函数：获取某个主分类下的细分小类
    const getSubCategory = (mainCat: string): string => {
      if (!isDetailed || mainCat === "品牌") return mainCat;
      const subRules = DETAILED_SUB_CATEGORY_RULES[mainCat];
      if (!subRules) return mainCat;

      for (const [subCat, rules] of Object.entries(subRules)) {
        if (rules.some(p => kw.includes(p.toLowerCase()))) return subCat;
      }
      return `其他${mainCat}`;
    };

    // 1. 品牌
    const allBrands = [...INITIAL_TOP_BRANDS, myBrand, ...(dnaProfile?.positive.brand || [])];
    if (checkBrandFuzzyMatch(kw, allBrands)) matchedTagsMap.set("品牌", getSubCategory("品牌"));

    // 2. 容量
    const sizePatterns = [...STATIC_CATEGORY_RULES.容量, ...(dnaProfile?.allCapacities || [])];
    if (sizePatterns.some(p => kw.includes(p.toLowerCase()))) matchedTagsMap.set("容量", getSubCategory("容量"));

    // 3. 其他（材质、场景、人群、功能、颜色）
    const checkCats = ["材质", "场景", "人群", "功能", "颜色"];
    checkCats.forEach(cat => {
      let dnaWords = [];
      if (dnaProfile) {
        if (cat === '材质') dnaWords = dnaProfile.positive.material;
        else if (cat === '场景') dnaWords = dnaProfile.positive.scenario;
        else if (cat === '人群') dnaWords = dnaProfile.positive.audience;
        else if (cat === '功能') dnaWords = dnaProfile.positive.function;
      }
      const combinedRules = [...STATIC_CATEGORY_RULES[cat], ...(dnaWords || [])];
      if (combinedRules.some(p => p && kw.includes(p.toLowerCase()))) {
        matchedTagsMap.set(cat, getSubCategory(cat));
      }
    });

    if (matchedTagsMap.size === 0) return "属性匹配";

    // 排序逻辑：如果有优先级分类（分群名对应的分类），将其排在第一位
    const resultTags: string[] = [];
    if (priorityCat && matchedTagsMap.has(priorityCat)) {
      resultTags.push(matchedTagsMap.get(priorityCat)!);
      matchedTagsMap.delete(priorityCat);
    }
    
    // 其余标签按默认顺序排列
    const remainingTags = Array.from(matchedTagsMap.values()).sort();
    return [...resultTags, ...remainingTags].join("+");
  };

  // 新增：识别搜索意图
  const getSearchIntent = (keyword: string): string => {
    const kw = keyword.toLowerCase().trim();
    
    // 1. 竞品意图
    if (checkBrandFuzzyMatch(kw, INITIAL_TOP_BRANDS)) return "竞品意图";
    
    // 2. 礼品/场景意图
    const isGift = GIFT_INTENT_WORDS.some(w => kw.includes(w));
    const isScenario = [...STATIC_CATEGORY_RULES.场景, ...STATIC_CATEGORY_RULES.人群].some(w => kw.includes(w));
    if (isGift || isScenario) return "礼品/场景意图";
    
    // 3. 类目意图与精准意图
    const hasCategoryWord = INTENT_CATEGORY_WORDS.some(w => kw.includes(w));
    const hasSpecificAttr = [...STATIC_CATEGORY_RULES.材质, ...STATIC_CATEGORY_RULES.功能, ...STATIC_CATEGORY_RULES.容量, ...STATIC_CATEGORY_RULES.颜色].some(w => kw.includes(w));
    
    if (hasCategoryWord && hasSpecificAttr) return "精准意图";
    if (hasCategoryWord) return "类目意图";
    
    return "宽泛意图";
  };

  // 新增：识别流量性质
  const getTrafficQuality = (keyword: string, tableType: 'A' | 'B' | 'C', reason: string = ''): string => {
    const kw = keyword.toLowerCase().trim();
    
    if (tableType === 'B') {
      if (reason.includes('品牌拦截')) return "品牌截流";
      if (GARBAGE_TRAFFIC_WORDS.some(w => kw.includes(w))) return "垃圾流量";
      if (ABSOLUTE_CATEGORY_INTERCEPT.some(w => kw.includes(w))) return "无关类目";
      return "属性冲突";
    }
    
    if (tableType === 'C') {
      const hasCategoryWord = INTENT_CATEGORY_WORDS.some(w => kw.includes(w));
      if (hasCategoryWord) return "弱相关核心词";
      const hasAttr = [...STATIC_CATEGORY_RULES.材质, ...STATIC_CATEGORY_RULES.功能, ...STATIC_CATEGORY_RULES.容量, ...STATIC_CATEGORY_RULES.场景, ...STATIC_CATEGORY_RULES.人群, ...STATIC_CATEGORY_RULES.颜色].some(w => kw.includes(w));
      if (hasAttr) return "长尾修饰词";
      return "高频噪音";
    }
    
    return "高价值精准词";
  };

  const handleUrlDnaAnalysis = async () => {
    if (!url) return;
    
    // 1. URL/ASIN 深度清洗：剔除所有追踪参数，只保留核心 dp 路径
    let targetUrl = url.trim();
    const asinRegex = /([A-Z0-9]{10})/i;
    const asinMatch = targetUrl.match(asinRegex);
    if (asinMatch) {
      const asin = asinMatch[1].toUpperCase();
      targetUrl = `https://www.amazon.com/dp/${asin}`;
      addLog(`🔍 识别并精简 ASIN: ${asin}`);
    }

    addLog(`🚀 启动深度解析: ${targetUrl}`);
    
    setIsAnalyzing(true);
    addLog(`📡 使用模型: ${AI_MODEL}`);
    addLog(`🔗 通过代理访问: ${PROXY_URL}`);
    
    const maxRetries = 3;
    let retryCount = 0;

    const runAnalysis = async (): Promise<any> => {
      try {
        addLog("🌐 正在通过 Jina Reader 获取网页真实内容...");
        let pageContent = "";
        try {
          // 移除自定义 Header 以降低 CORS 预检失败概率，直接获取文本内容
          const readerResponse = await fetch(`https://r.jina.ai/${targetUrl}`);
          if (readerResponse.ok) {
            const readerText = await readerResponse.text();
            pageContent = readerText.substring(0, 8000);
            addLog(`✅ 成功读取页面核心信息 (${pageContent.length} 字符)`);
          } else {
            addLog(`⚠️ 抓取服务不可用 (状态: ${readerResponse.status})，切换至推理分析`);
          }
        } catch (scrapError) {
          console.error("Scraping error:", scrapError);
          addLog("⚠️ 网页抓取受阻（网络或跨域限制），已切换至推理模式");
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

        3. 请【务必】输出纯 JSON 格式，不要包含任何 Markdown 代码块包裹以外的文字说明。
        4. JSON 中的字符串值请确保不包含未转义的双引号。

        输出格式模板（必须严格遵守）：
        {
          "title": "完整产品名",
          "brand": "品牌",
          "style": "产品风格",
          "allCapacities": ["所有规格"],
          "positive": {
            "brand": ["品牌名变体"],
            "material": ["收集到的所有材质词"],
            "scenario": ["收集到的所有场景词"],
            "audience": ["收集到的所有受众词"],
            "function": ["收集到的所有功能词"],
            "capacity": ["所有规格数值"],
            "discoveredKeywords": ["穷举出的所有相关细节特征词"]
          },
          "negative": {
            "conflicts": ["挖掘出的所有逻辑不相关词/冲突词"],
            "competitors": ["该品类下至少 20 个主流竞品品牌"],
            "categoryBlacklist": ["所有不相关的干扰词、不匹配的属性词"]
          },
          "reasoning": "请详细说明分析过程，注意不要在字符串内部使用未转义的双引号（中文）。"
        }`;
        
        addLog(`发送请求 (尝试 ${retryCount + 1})...`);
        const response = await fetch(`${PROXY_URL}/api/chat`, {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json'
          },
          body: JSON.stringify({
            model: AI_MODEL,
            messages: [
              { role: 'system', content: '你是一个专业的亚马逊产品分析助手，严格只返回 JSON 格式数据。' },
              { role: 'user', content: prompt }
            ],
            temperature: 0.1,
          })
        });

        if (!response.ok) {
          const err = await response.json();
          const errMsg = err.error?.message || JSON.stringify(err) || `HTTP ${response.status}`;
          addLog(`❌ API 报错: ${errMsg}`);
          throw new Error(errMsg);
        }

        const result = await response.json();
        addLog("✅ 解析成功，正在处理数据...");
        const content = result.choices[0].message.content;
        const parsed = extractJson(content || '');
        if (!parsed) {
          throw new Error("解析 AI 返回的 JSON 失败，请重试。");
        }
        return parsed;
      } catch (error: any) {
        if (error.message?.includes('429')) {
          if (retryCount < maxRetries) {
            retryCount++;
            const delay = Math.pow(2, retryCount) * 1000;
            addLog(`⏳ 触发限流，${delay}ms 后重试...`);
            await new Promise(r => setTimeout(r, delay));
            return runAnalysis();
          }
        }
        throw error;
      }
    };

    try {
      const data = await runAnalysis();
      if (data) {
        setDnaProfile(data);
        setConfig(prev => {
          const banks = [...prev.wordBanks];
          
          // --- 包含库同步 ---
          const syncInclude = (bankId: string, dnaKey: keyof typeof data.positive) => {
            const bank = banks.find(b => b.id === bankId);
            if (bank && data.positive[dnaKey]) {
              bank.keywords = Array.from(new Set([...bank.keywords, ...data.positive[dnaKey]]));
            }
          };

          syncInclude('inc-1', 'brand');
          syncInclude('inc-2', 'audience');
          syncInclude('inc-3', 'scenario');
          syncInclude('inc-4', 'capacity');
          syncInclude('inc-5', 'material');
          syncInclude('inc-6', 'function');
          // 'discoveredKeywords' 作为一个通用的词库，如果没有对应 ID，可以根据需求处理，这里暂时跳过或合并

          // --- 拦截库同步 ---
          // 竞品排除
          const topBank = banks.find(b => b.id === 'exc-1' || b.name.includes('分群品牌'));
          if (topBank) topBank.keywords = Array.from(new Set([...topBank.keywords, ...data.negative.competitors]));

          // 属性冲突 (规格+人群)
          const logicBank = banks.find(b => b.id === 'logic-conflicts' || b.id === 'exc-4');
          if (logicBank) logicBank.keywords = Array.from(new Set([...logicBank.keywords, ...data.negative.conflicts]));

          // 配件/品类黑名单
          const catBank = banks.find(b => b.id === 'category-conflicts' || b.id === 'exc-5');
          if (catBank) {
            const blacklist = data.negative.categoryBlacklist || [];
            catBank.keywords = Array.from(new Set([...catBank.keywords, ...blacklist]));
          }

          return { ...prev, wordBanks: banks };
        });
      }
    } catch (e) {
      console.error(e);
      alert("AI 深度解析失败，请检查 URL 后重试。");
    } finally {
      setIsAnalyzing(false);
    }
  };

  const runProcessing = useCallback(() => {
    if (!rawRows.length || !keywordColumn) return;
    setIsProcessing(true);
    
    setTimeout(() => {
      const includeBanks = config.wordBanks.filter(b => b.type === 'include');
      const excludeBanks = config.wordBanks.filter(b => b.type === 'exclude');
      
      const tableA: any[] = [];
      const tableB: any[] = [];
      const tableC: any[] = [];

      // Initialize group tables for both include and exclude banks
      const groupTables: { [key: string]: any[] } = {};
      config.wordBanks.forEach(bank => {
        groupTables[bank.id] = [];
      });

      // 应用可选的行过滤
      const filteredRows = filterColumn && filterValue 
        ? rawRows.filter(row => {
            const rowVal = row[filterColumn];
            if (rowVal === undefined || rowVal === null) return false;
            return String(rowVal).trim() === String(filterValue).trim();
          })
        : rawRows;

      filteredRows.forEach(row => {
        const kw = String(row[keywordColumn] || '');
        
        // --- 核心策略：Table B 拦截优先 ---
        let isExcluded = false;
        let excludeReason = '';

        for (const bank of excludeBanks) {
          // 获取当前分群对应的主要属性分类（用于标签排序）
          const priorityCat = ["品牌", "人群", "场景", "容量", "材质", "功能"].find(c => bank.name.includes(c));
          
          // Special handling for brand fuzzy match if it's the brand bank
          if (bank.id === 'exc-1' || bank.name === '分群品牌' || bank.id === 'top-brands' || bank.name.includes('品牌')) {
            const matchedBrand = checkBrandFuzzyMatch(kw, bank.keywords);
            if (matchedBrand) {
              isExcluded = true;
              excludeReason = `[品牌拦截] ${matchedBrand}`;
              groupTables[bank.id].push(insertColumnsAfterKeyword(row, keywordColumn, { 
                "属性分类": generateTags(kw, true, priorityCat),
                "搜索意图": getSearchIntent(kw),
                "流量性质": getTrafficQuality(kw, 'B', excludeReason),
                "详细拦截原因": excludeReason 
              }));
              break;
            }
          } else {
            const matched = bank.keywords.find(k => k && kw.toLowerCase().includes(k.toLowerCase().trim()));
            if (matched) {
              isExcluded = true;
              excludeReason = `[逻辑冲突] ${matched} (${bank.name})`;
              groupTables[bank.id].push(insertColumnsAfterKeyword(row, keywordColumn, { 
                "属性分类": generateTags(kw, true, priorityCat),
                "搜索意图": getSearchIntent(kw),
                "流量性质": getTrafficQuality(kw, 'B', excludeReason),
                "详细拦截原因": excludeReason 
              }));
              break;
            }
          }
        }

        if (isExcluded) {
          tableB.push(insertColumnsAfterKeyword(row, keywordColumn, { 
            "属性分类": generateTags(kw),
            "搜索意图": getSearchIntent(kw),
            "流量性质": getTrafficQuality(kw, 'B', excludeReason),
            "详细拦截原因": excludeReason 
          }));
        } else {
          // --- DNA 命中逻辑 ---
          let isTarget = false;
          let matchedTags: string[] = [];
          
          includeBanks.forEach(bank => {
            const hits = bank.keywords.filter(k => k && kw.toLowerCase().includes(k.toLowerCase().trim()));
            if (hits.length > 0) {
              isTarget = true;
              matchedTags.push(...hits);
              
              // 获取当前分群对应的主要属性分类（用于标签排序）
              const priorityCat = ["品牌", "人群", "场景", "容量", "材质", "功能"].find(c => bank.name.includes(c));

              // Add to group table
              const rowWithTags = insertColumnsAfterKeyword(row, keywordColumn, { 
                "属性分类": generateTags(kw, true, priorityCat),
                "搜索意图": getSearchIntent(kw),
                "流量性质": getTrafficQuality(kw, 'A'),
                "DNA匹配项": Array.from(new Set(hits)).join(', ')
              });
              groupTables[bank.id].push(rowWithTags);
            }
          });

          if (isTarget) {
            tableA.push(insertColumnsAfterKeyword(row, keywordColumn, { 
              "属性分类": generateTags(kw),
              "搜索意图": getSearchIntent(kw),
              "流量性质": getTrafficQuality(kw, 'A'),
              "DNA匹配项": Array.from(new Set(matchedTags)).join(', ')
            }));
          } else {
            tableC.push(insertColumnsAfterKeyword(row, keywordColumn, { 
              "属性分类": generateTags(kw),
              "搜索意图": getSearchIntent(kw),
              "流量性质": getTrafficQuality(kw, 'C'),
              "处理建议": "不含已知冲突，关联度偏中性" 
            }));
          }
        }
      });

      const finalResults = [
        { name: 'TABLE A: 投放相关 (符合本品 DNA)', data: tableA, count: tableA.length, color: 'indigo' },
        { name: 'TABLE B: 冲突拦截 (品牌/图案/规格)', data: tableB, count: tableB.length, color: 'red' },
        { name: 'TABLE C: 弱相关 (需进一步审计)', data: tableC, count: tableC.length, color: 'amber' }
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
    }, 1000);
  }, [rawRows, keywordColumn, config.wordBanks, dnaProfile, myBrand, filterColumn, filterValue]);

  const parseFile = (file: File) => {
    if (file.size > 50 * 1024 * 1024) {
      alert('文件大小不能超过 50MB');
      return;
    }
    setIsUploading(true);
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const workbook = XLSX.read(e.target?.result, { type: 'array' });
        const json: any[] = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], { defval: "", raw: false });
        if (json && json.length > 0) {
          setAvailableColumns(Object.keys(json[0]));
          setRawRows(json);
          setFileInfo({ name: file.name, count: json.length });
          const autoKey = Object.keys(json[0]).find(k => /keyword|关键词|搜索词/i.test(k));
          if (autoKey) setKeywordColumn(autoKey);
          else setShowColumnSelector(true);
        } else {
          alert("表格数据为空，请检查文件");
        }
      } catch (err) {
        console.error("Parse file error:", err);
        alert("解析文件失败，请确保上传的是有效的 Excel 文件");
      } finally {
        setIsUploading(false);
      }
    };
    reader.onerror = () => {
      alert("文件读取失败");
      setIsUploading(false);
    };
    reader.readAsArrayBuffer(file);
  };

  const onDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(true);
  };

  const onDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
  };

  const onDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    const files = e.dataTransfer.files;
    if (files && files.length > 0) {
      parseFile(files[0]);
    }
  };

  // 辅助函数：在关键词列之后插入新列
  const insertColumnsAfterKeyword = (row: any, keywordCol: string, newCols: any) => {
    const keys = Object.keys(row);
    const keywordIndex = keys.indexOf(keywordCol);
    
    if (keywordIndex === -1) {
      return { ...row, ...newCols };
    }

    const result: any = {};
    // 添加关键词列及之前的列
    for (let i = 0; i <= keywordIndex; i++) {
      result[keys[i]] = row[keys[i]];
    }
    // 插入新分析列
    Object.assign(result, newCols);
    // 添加剩余列
    for (let i = keywordIndex + 1; i < keys.length; i++) {
      result[keys[i]] = row[keys[i]];
    }
    return result;
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 pb-20 font-sans">
      <header className="bg-white border-b border-slate-200 sticky top-0 z-40 shadow-sm px-10 h-20 flex items-center justify-between">
        <div className="flex-1 flex items-center">
          <div className="flex items-center space-x-4">
            <div className="w-12 h-12 bg-indigo-600 rounded-2xl flex items-center justify-center shadow-lg shadow-indigo-100">
              <ShieldCheckIcon className="w-7 h-7 text-white" />
            </div>
            <div>
              <h1 className="font-black text-2xl tracking-tighter uppercase italic text-slate-800"><span className="text-slate-400 not-italic">广告 </span>关键词 <span className="text-slate-400 not-italic"> 分析系统</span></h1>
            </div>
          </div>
        </div>

        <nav className="flex items-center bg-slate-100 p-1.5 rounded-2xl relative">
          <button 
            ref={keywordsRef}
            onClick={() => setActiveTab('keywords')}
            className={`px-6 py-2.5 rounded-xl text-xs font-black uppercase tracking-widest transition-all duration-300 relative z-10 ${activeTab === 'keywords' ? 'text-indigo-600' : 'text-slate-500 hover:text-slate-700'}`}
          >
            关键词分析
          </button>
          <button 
            ref={adFilterRef}
            onClick={() => setActiveTab('ad-filter')}
            className={`px-6 py-2.5 rounded-xl text-xs font-black uppercase tracking-widest transition-all duration-300 relative z-10 ${activeTab === 'ad-filter' ? 'text-indigo-600' : 'text-slate-500 hover:text-slate-700'}`}
          >
            广告数据筛选
          </button>
          <button 
            ref={abaInsightRef}
            onClick={() => setActiveTab('aba-insight')}
            className={`px-6 py-2.5 rounded-xl text-xs font-black uppercase tracking-widest transition-all duration-300 relative z-10 ${activeTab === 'aba-insight' ? 'text-indigo-600' : 'text-slate-500 hover:text-slate-700'}`}
          >
            ABA 关键词洞察
          </button>
          {/* 滑动背景指示器 */}
          <div 
            className="absolute bg-white rounded-xl shadow-sm transition-all duration-300 ease-out"
            style={{
              left: `${indicatorStyle.left}px`,
              width: `${indicatorStyle.width}px`,
              height: 'calc(100% - 12px)',
              top: '6px'
            }}
          />
        </nav>
        
        <div className="flex-1 flex items-center justify-end space-x-4">
          <div className="text-right mr-4">
            <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">系统状态</p>
            <p className="text-xs font-bold text-emerald-500 flex items-center justify-end">
              <span className="w-1.5 h-1.5 bg-emerald-500 rounded-full mr-2 animate-pulse" />
              已连接
            </p>
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-10 py-10 space-y-10">
        <div className={activeTab === 'keywords' ? 'block animate-in fade-in slide-in-from-bottom-4 duration-700' : 'hidden'}>
          <div className="space-y-10">
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-10">
              {/* 左侧审计面板 */}
              <section className="lg:col-span-8 bg-white rounded-[3rem] p-10 border border-slate-100 shadow-[0_20px_50px_rgba(0,0,0,0.04)] space-y-8 relative overflow-hidden">
                <div className="flex items-center justify-between relative z-10">
                  <div className="flex items-center space-x-5">
                    <div className="w-12 h-12 bg-indigo-50 text-indigo-600 rounded-2xl flex items-center justify-center shadow-sm shadow-indigo-100/50">
                      <AdjustmentsHorizontalIcon className="w-6 h-6" />
                    </div>
                    <h2 className="text-2xl font-black tracking-tight text-slate-800 uppercase">网页深度分析</h2>
                  </div>
                  <button 
                    onClick={runProcessing}
                    disabled={isProcessing || !fileInfo}
                    className="px-10 py-4 bg-indigo-600 text-white rounded-2xl font-black text-xs uppercase tracking-widest hover:bg-indigo-700 transition-all shadow-xl shadow-indigo-200 flex items-center disabled:opacity-30 active:scale-95 group"
                  >
                    {isProcessing ? <ArrowPathIcon className="w-4 h-4 animate-spin mr-3" /> : <RocketLaunchIcon className="w-4 h-4 mr-3 group-hover:translate-x-1 group-hover:-translate-y-1 transition-transform" />}
                    启动关键词分类
                  </button>
                </div>

                <div className="grid grid-cols-2 gap-6 bg-slate-50/40 p-8 rounded-[2rem] border border-slate-100/50 relative z-10">
                  <div className="space-y-2">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-[0.15em] px-1">本品品牌锚点</label>
                    <div className="relative group">
                      <input value={myBrand} onChange={e => setMyBrand(e.target.value)} className="w-full px-6 py-4 bg-white border border-slate-200 rounded-xl font-black text-indigo-600 outline-none shadow-sm focus:border-indigo-400 focus:ring-4 focus:ring-indigo-500/5 transition-all" />
                      <TagIcon className="w-4 h-4 text-slate-300 absolute right-5 top-1/2 -translate-y-1/2 group-focus-within:text-indigo-400 transition-colors" />
                    </div>
                  </div>
                  <div className="space-y-2">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-[0.15em] px-1">关键词映射列</label>
                    <button onClick={() => { setSelectorType('keyword'); fileInfo && setShowColumnSelector(true); }} className="w-full flex justify-between items-center px-6 py-4 bg-white border border-slate-200 rounded-xl font-black text-slate-700 shadow-sm hover:border-indigo-300 hover:bg-slate-50/50 transition-all">
                       <span className="truncate">{keywordColumn || '点击选择列'}</span>
                       <TableCellsIcon className="w-4 h-4 text-slate-300" />
                    </button>
                  </div>
                  
                  <div className="col-span-2 grid grid-cols-2 gap-6 pt-6 border-t border-slate-200/50 mt-2">
                    <div className="space-y-2">
                      <label className="h-5 text-[10px] font-black text-slate-400 uppercase tracking-[0.15em] px-1 flex items-center justify-between">
                        <span>过滤列 (可选)</span>
                        {filterColumn && <button onClick={() => { setFilterColumn(''); setFilterValue(''); }} className="text-indigo-600 hover:text-indigo-700 font-bold transition-colors">重置</button>}
                      </label>
                      <button 
                        onClick={() => { setSelectorType('filter'); fileInfo && setShowColumnSelector(true); }} 
                        className={`w-full h-[60px] flex justify-between items-center px-6 border rounded-xl font-black text-sm transition-all ${filterColumn ? 'bg-indigo-50 border-indigo-200 text-indigo-600' : 'bg-white border-slate-200 text-slate-400 hover:border-slate-300'}`}
                      >
                        <span className="truncate">{filterColumn || '选择属性列'}</span>
                        <AdjustmentsHorizontalIcon className="w-4 h-4 opacity-40" />
                      </button>
                    </div>
                    <div className="space-y-2">
                      <label className="h-5 text-[10px] font-black text-slate-400 uppercase tracking-[0.15em] px-1 flex items-center">
                        过滤值 (可选)
                      </label>
                      <div className="relative">
                        <select 
                          disabled={!filterColumn}
                          value={filterValue}
                          onChange={e => setFilterValue(e.target.value)}
                          className={`w-full h-[60px] px-6 border rounded-xl font-black text-sm outline-none transition-all appearance-none cursor-pointer ${filterValue ? 'bg-indigo-50 border-indigo-200 text-indigo-600' : 'bg-white border-slate-200 text-slate-400 disabled:opacity-30'}`}
                        >
                          <option value="">{filterColumn ? '所有内容' : '请先选列'}</option>
                          {filterColumn && Array.from(new Set(rawRows.map(r => String(r[filterColumn] || '')).filter(Boolean))).sort().map(val => (
                            <option key={val} value={val}>{val}</option>
                          ))}
                        </select>
                        <div className="absolute right-5 top-1/2 -translate-y-1/2 pointer-events-none opacity-40">
                          <svg className="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth={3} d="M19 9l-7 7-7-7" /></svg>
                        </div>
                      </div>
                    </div>
                  </div>
                </div>

                {/* AI 诊断引擎卡片 */}
                <div className="bg-slate-900 rounded-[2.5rem] p-10 text-white space-y-8 shadow-2xl shadow-slate-900/20 relative group">
                  <div className="absolute inset-0 bg-gradient-to-br from-indigo-500/10 to-transparent opacity-0 group-hover:opacity-100 transition-opacity rounded-[2.5rem] pointer-events-none" />
                  <div className="flex items-center space-x-4 relative z-10">
                    <div className="p-3 bg-white/10 rounded-xl backdrop-blur-md"><SparklesIcon className="w-6 h-6 text-indigo-400 animate-pulse" /></div>
                    <div>
                      <h4 className="text-lg font-black tracking-tight uppercase italic">AI URL DNA & 冲突诊断引擎</h4>
                      <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mt-1">自动识别冲突规格、枚举拦截词、细分受众冲突</p>
                    </div>
                  </div>
                  
                  <div className="flex gap-4 relative z-10">
                    <div className="flex-1 relative group/input">
                      <input 
                        value={url} 
                        onChange={e => setUrl(e.target.value)}
                        placeholder="粘贴亚马逊产品链接或 ASIN 码 (如: B0C1234567)..." 
                        className="w-full px-8 py-5 bg-white/5 border border-white/10 rounded-2xl font-medium text-sm outline-none focus:bg-white/10 focus:border-indigo-500/50 transition-all placeholder:text-slate-600"
                      />
                      <LinkIcon className="w-5 h-5 text-slate-700 absolute right-6 top-1/2 -translate-y-1/2 group-focus-within/input:text-indigo-400 transition-colors" />
                    </div>
                    <button 
                      onClick={handleUrlDnaAnalysis}
                      disabled={isAnalyzing || !url}
                      className="px-8 py-5 bg-indigo-500 text-white rounded-2xl font-black text-xs uppercase tracking-widest hover:bg-indigo-400 transition-all shadow-lg shadow-indigo-500/20 flex items-center disabled:opacity-30 active:scale-95 whitespace-nowrap"
                    >
                      {isAnalyzing ? <ArrowPathIcon className="w-4 h-4 animate-spin mr-3" /> : <BeakerIcon className="w-4 h-4 mr-3" />}
                      深度解析
                    </button>
                  </div>
                  
                  {/* 工作台日志已移除，改为后台终端显示 */}
                  
                  {dnaProfile && (
                    <div className="space-y-8 animate-in fade-in slide-in-from-top-4 duration-500">
                       <div className="p-8 bg-white/5 rounded-[2rem] border border-white/10">
                          <div className="flex items-center space-x-3 mb-6">
                             <ChatBubbleLeftRightIcon className="w-5 h-5 text-indigo-400" />
                             <p className="text-[10px] font-black uppercase text-indigo-400 tracking-widest">分析诊断报告 (AI Reasoning)</p>
                          </div>
                          <p className="text-xs text-slate-400 leading-relaxed italic">"{dnaProfile.reasoning}"</p>
                       </div>
                       
                       <div className="grid grid-cols-2 gap-8">
                          <div className="p-8 bg-white/5 rounded-[2rem] border border-white/10 flex flex-col">
                             <p className="text-[10px] font-black uppercase text-emerald-400 mb-6 tracking-widest flex items-center">
                               <CheckCircleIcon className="w-4 h-4 mr-2" /> 正向本品基因
                             </p>
                             <div className="flex-1 max-h-[300px] overflow-y-auto pr-2 [&::-webkit-scrollbar]:w-1.5 [&::-webkit-scrollbar-track]:bg-white/5 [&::-webkit-scrollbar-thumb]:bg-white/20 [&::-webkit-scrollbar-thumb]:rounded-full hover:[&::-webkit-scrollbar-thumb]:bg-white/30 transition-colors">
                               <div className="flex flex-wrap gap-2.5">
                                  {Array.from(new Set(Object.values(dnaProfile.positive).flat().filter(Boolean))).map((t, i) => (
                                    <span key={`${t}-${i}`} className="px-3 py-1.5 bg-emerald-500/20 text-emerald-300 rounded-xl text-[10px] font-bold border border-emerald-500/30">{t}</span>
                                  ))}
                               </div>
                             </div>
                          </div>
                          <div className="p-8 bg-white/5 rounded-[2rem] border border-white/10 flex flex-col">
                             <p className="text-[10px] font-black uppercase text-red-400 mb-6 tracking-widest flex items-center">
                               <NoSymbolIcon className="w-4 h-4 mr-2" /> 已标记拦截词
                             </p>
                             <div className="flex-1 max-h-[300px] overflow-y-auto pr-2 [&::-webkit-scrollbar]:w-1.5 [&::-webkit-scrollbar-track]:bg-white/5 [&::-webkit-scrollbar-thumb]:bg-white/20 [&::-webkit-scrollbar-thumb]:rounded-full hover:[&::-webkit-scrollbar-thumb]:bg-white/30 transition-colors">
                               <div className="flex flex-wrap gap-2.5">
                                  {Array.from(new Set([...dnaProfile.negative.conflicts, ...dnaProfile.negative.competitors, ...dnaProfile.negative.categoryBlacklist])).map((t, i) => (
                                    <span key={`${t}-${i}`} className="px-3 py-1.5 bg-red-500/20 text-red-300 rounded-xl text-[10px] font-bold border border-red-500/30">{t}</span>
                                  ))}
                               </div>
                             </div>
                          </div>
                       </div>
                    </div>
                  )}
                </div>
              </section>

              {/* 右侧上传与统计 */}
              <aside className="lg:col-span-4 space-y-8">
                <div 
                  onDragOver={onDragOver}
                  onDragLeave={onDragLeave}
                  onDrop={onDrop}
                  onClick={() => !isUploading && fileInputRef.current?.click()}
                  className={`group relative h-full min-h-[400px] border-2 border-dashed rounded-[3rem] transition-all flex flex-col items-center justify-center p-10 cursor-pointer overflow-hidden ${
                    isDragging 
                    ? 'border-indigo-500 bg-indigo-50/50' 
                    : isUploading
                      ? 'border-slate-200 bg-slate-50 cursor-wait'
                      : fileInfo 
                        ? 'border-emerald-200 bg-emerald-50/20 hover:border-emerald-300' 
                        : 'border-slate-200 bg-white hover:border-indigo-300 hover:bg-slate-50/50'
                  }`}
                >
                  <input type="file" ref={fileInputRef} onChange={e => e.target.files?.[0] && parseFile(e.target.files[0])} className="hidden" accept=".xlsx,.xls" />
                  
                  {isUploading ? (
                    <div className="text-center space-y-6 relative z-10">
                      <div className="w-20 h-20 bg-indigo-50 text-indigo-500 rounded-[2rem] flex items-center justify-center mx-auto animate-spin">
                        <ArrowPathIcon className="w-10 h-10" />
                      </div>
                      <div>
                        <p className="text-slate-800 font-black text-lg">正在解析文件...</p>
                        <p className="text-indigo-500 text-[10px] font-black uppercase tracking-widest mt-1 animate-pulse">大文件解析较慢，请耐心等待</p>
                      </div>
                    </div>
                  ) : fileInfo ? (
                    <div className="text-center space-y-6 relative z-10 animate-in zoom-in duration-300">
                      <div className="w-20 h-20 bg-emerald-100 text-emerald-600 rounded-[2rem] flex items-center justify-center mx-auto shadow-sm">
                        <CheckCircleIcon className="w-10 h-10" />
                      </div>
                      <div>
                        <p className="text-emerald-900 font-black text-lg truncate max-w-[200px]">{fileInfo.name}</p>
                        <p className="text-emerald-600/60 text-[10px] font-black uppercase tracking-widest mt-1">{fileInfo.count} 条关键词已就绪</p>
                      </div>
                      <button className="text-emerald-700 text-[10px] font-black uppercase tracking-widest hover:text-emerald-800 underline underline-offset-4 transition-colors">更换文件</button>
                    </div>
                  ) : (
                    <div className="text-center space-y-6 relative z-10">
                      <div className="w-20 h-20 bg-slate-50 text-slate-300 rounded-[2rem] flex items-center justify-center mx-auto group-hover:scale-110 group-hover:text-indigo-400 transition-all duration-500">
                        <CloudArrowUpIcon className="w-10 h-10" />
                      </div>
                      <div>
                        <p className="text-slate-800 font-black text-lg">请上传文件</p>
                        <p className="text-slate-400 text-[10px] font-black uppercase tracking-widest mt-1">拖拽 Excel 或点击上传 (最大 50MB)</p>
                      </div>
                    </div>
                  )}
                  
                  {/* 背景装饰 */}
                  <div className="absolute -bottom-10 -right-10 w-40 h-40 bg-slate-100/50 rounded-full blur-3xl group-hover:bg-indigo-100/50 transition-colors" />
                </div>
              </aside>
            </div>

            {/* 逻辑词库管理 */}
            <section className="bg-white rounded-[3rem] p-10 border border-slate-100 shadow-[0_20px_50px_rgba(0,0,0,0.04)] space-y-10">
              <div className="flex items-center justify-between">
                <div className="flex items-center space-x-5">
                  <div className="w-12 h-12 bg-slate-900 text-white rounded-2xl flex items-center justify-center shadow-lg shadow-slate-200">
                    <CommandLineIcon className="w-6 h-6" />
                  </div>
                  <div>
                    <h2 className="text-2xl font-black tracking-tight text-slate-800 uppercase italic">核心拦截与 DNA 逻辑库</h2>
                    <p className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mt-1">管理自动生成的 DNA 属性词与手动拦截规则</p>
                  </div>
                </div>
                
                <div className="flex items-center space-x-6">
                  <div className="flex bg-slate-100 p-1.5 rounded-2xl">
                    <button onClick={() => setLogicTab('include')} className={`px-8 py-2.5 rounded-xl font-black text-xs uppercase tracking-widest transition-all ${logicTab === 'include' ? 'bg-white text-indigo-600 shadow-sm' : 'text-slate-400 hover:text-slate-600'}`}>包含库</button>
                    <button onClick={() => setLogicTab('exclude')} className={`px-8 py-2.5 rounded-xl font-black text-xs uppercase tracking-widest transition-all ${logicTab === 'exclude' ? 'bg-white text-red-600 shadow-sm' : 'text-slate-400 hover:text-slate-600'}`}>拦截库</button>
                  </div>
                  <button 
                    onClick={addNewBank}
                    className="px-6 py-4 bg-slate-900 text-white rounded-xl text-[10px] font-black uppercase tracking-widest hover:bg-slate-800 transition-all active:scale-95 flex items-center space-x-2"
                  >
                    <PlusIcon className="w-4 h-4" />
                    <span>新建分群</span>
                  </button>
                </div>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-8">
                {config.wordBanks
                  .filter(b => b.type === logicTab)
                  .map(bank => (
                    <WordBankCard 
                      key={bank.id} 
                      bank={bank} 
                      onUpdate={u => setConfig({...config, wordBanks: config.wordBanks.map(b => b.id === bank.id ? {...b, ...u} : b)})} 
                      onRemove={() => setConfig({...config, wordBanks: config.wordBanks.filter(b => b.id !== bank.id)})} 
                      colorScheme={logicTab === 'include' ? 'blue' : 'red'}
                    />
                  ))}
              </div>
            </section>

            {/* 结果看板 */}
            {results.length > 0 && (
              <div className="space-y-12 animate-in slide-in-from-bottom-12 duration-700">
                {/* 1. 总表汇总 */}
                <div className="space-y-6">
                  <h3 className="text-2xl font-black text-slate-800 flex items-center space-x-2">
                    <div className="w-1.5 h-7 bg-indigo-600 rounded-full" />
                    <span>核心结果汇总</span>
                  </h3>
                  <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                    {results.slice(0, 3).map((res, idx) => (
                      <ResultCard key={idx} res={res} setPreviewData={setPreviewData} handleDownload={handleDownload} />
                    ))}
                  </div>
                </div>

                {/* 2. 包含分群 */}
                {results.slice(3).filter(r => r.name.includes('(包含)')).length > 0 && (
                  <div className="space-y-6">
                    <h3 className="text-2xl font-black text-slate-800 flex items-center space-x-2">
                      <div className="w-1.5 h-7 bg-blue-500 rounded-full" />
                      <span>包含逻辑分群</span>
                    </h3>
                    <div className="grid grid-cols-1 md:grid-cols-4 lg:grid-cols-5 gap-4">
                      {results.slice(3).filter(r => r.name.includes('(包含)')).map((res, idx) => (
                        <ResultCard key={idx} res={res} isSmall setPreviewData={setPreviewData} handleDownload={handleDownload} />
                      ))}
                    </div>
                  </div>
                )}

                {/* 3. 拦截分群 */}
                {results.slice(3).filter(r => r.name.includes('(拦截)')).length > 0 && (
                  <div className="space-y-6">
                    <h3 className="text-2xl font-black text-slate-800 flex items-center space-x-2">
                      <div className="w-1.5 h-7 bg-red-500 rounded-full" />
                      <span>拦截逻辑分群</span>
                    </h3>
                    <div className="grid grid-cols-1 md:grid-cols-4 lg:grid-cols-5 gap-4">
                      {results.slice(3).filter(r => r.name.includes('(拦截)')).map((res, idx) => (
                        <ResultCard key={idx} res={res} isSmall setPreviewData={setPreviewData} handleDownload={handleDownload} />
                      ))}
                    </div>
                  </div>
                )}
              </div>
            )}
          </div>
        </div>

        <div className={activeTab === 'ad-filter' ? 'block animate-in fade-in slide-in-from-bottom-4 duration-700' : 'hidden'}>
          <AdFilter />
        </div>

        <div className={activeTab === 'aba-insight' ? 'block animate-in fade-in slide-in-from-bottom-4 duration-700' : 'hidden'}>
          <ABAInsight />
        </div>

        {previewData && (
          <div className="fixed top-20 inset-x-0 bottom-0 z-50 flex items-center justify-center p-8 bg-white/5 backdrop-blur-xl animate-in fade-in duration-300">
             <div className="bg-white rounded-[3rem] w-full max-w-7xl h-[90vh] flex flex-col overflow-hidden shadow-[0_32px_64px_-12px_rgba(0,0,0,0.14)] border border-slate-100">
                <div className="px-12 py-6 border-b border-slate-100 flex items-center justify-between bg-white">
                   <div>
                      <h3 className="text-2xl font-black text-slate-800 tracking-tight italic uppercase italic">{previewData.name}</h3>
                      <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest mt-1 flex items-center italic">
                         <span className="w-2 rounded-full bg-emerald-500 mr-2 animate-pulse" />
                         共计 {previewData.data.length} 条数据，每页显示 {previewPageSize} 条
                      </p>
                   </div>
                   <div className="flex items-center space-x-4">
                      <button 
                        onClick={() => handleDownload(previewData.name, previewData.data)}
                        className="px-6 py-2.5 bg-slate-900 text-white rounded-xl font-black text-[10px] uppercase tracking-widest hover:bg-slate-800 transition-all shadow-sm flex items-center active:scale-95"
                      >
                        <DocumentArrowDownIcon className="w-4 h-4 mr-2" />
                        下载结果
                      </button>
                      <button 
                        onClick={() => {
                          setPreviewData(null);
                          setPreviewCurrentPage(1);
                        }} 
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
                               {Object.keys(previewData.data[0] || {}).map(k => <th key={k} className="px-10 py-6 border-r border-slate-800 last:border-0 whitespace-nowrap">{k}</th>)}
                             </tr>
                           </thead>
                           <tbody className="divide-y divide-slate-100">
                             {previewData.data.slice((previewCurrentPage - 1) * previewPageSize, previewCurrentPage * previewPageSize).map((row: any, i: number) => (
                               <tr key={i} className="hover:bg-indigo-50/40 transition-colors">
                                 {Object.entries(row).map(([k, v], j) => (
                                   <td key={j} className={`px-10 py-5 text-[11px] font-medium border-r border-slate-50 last:border-0 whitespace-nowrap ${
                                     k.includes('拦截原因') ? 'text-red-500 font-black' : 
                                     k === '属性分类' ? 'text-indigo-600 font-black' : 
                                     k === '搜索意图' ? 'text-emerald-600 font-black' : 
                                     k === '流量性质' ? 'text-amber-600 font-black' : 
                                     'text-slate-700'
                                   }`}>
                                      {String(v)}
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
                          显示第 {(previewCurrentPage - 1) * previewPageSize + 1} - {Math.min(previewCurrentPage * previewPageSize, previewData.data.length)} 条记录，共 {previewData.data.length} 条
                        </p>
                        <div className="flex items-center space-x-3">
                          <button 
                            onClick={() => setPreviewCurrentPage(prev => Math.max(1, prev - 1))}
                            disabled={previewCurrentPage === 1}
                            className="w-10 h-10 bg-white shadow-sm hover:bg-slate-100 rounded-xl flex items-center justify-center transition-all disabled:opacity-20 text-slate-600 active:scale-90"
                          >
                            <ChevronLeftIcon className="w-5 h-5" />
                          </button>
                          <div className="flex items-center bg-white rounded-xl px-6 py-2.5 border border-slate-100 shadow-sm">
                            <span className="text-[10px] font-black text-indigo-600 tracking-widest">{previewCurrentPage}</span>
                            <span className="mx-3 text-[10px] font-black text-slate-300">/</span>
                            <span className="text-[10px] font-black text-slate-400 tracking-widest">{Math.ceil(previewData.data.length / previewPageSize)}</span>
                          </div>
                          <button 
                            onClick={() => setPreviewCurrentPage(prev => Math.min(Math.ceil(previewData.data.length / previewPageSize), prev + 1))}
                            disabled={previewCurrentPage === Math.ceil(previewData.data.length / previewPageSize)}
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

        {showColumnSelector && (
          <div className="fixed inset-0 z-[60] flex items-center justify-center p-6 bg-slate-900/60 backdrop-blur-xl animate-in fade-in duration-300">
            <div className="bg-white rounded-[3rem] w-full max-w-xl shadow-2xl border border-white/20 overflow-hidden animate-in zoom-in-95 duration-200 relative">
              {/* 关闭按钮 */}
              <button 
                onClick={() => setShowColumnSelector(false)} 
                className="absolute right-8 top-8 w-12 h-12 bg-slate-50 hover:bg-red-50 text-slate-400 hover:text-red-500 rounded-2xl flex items-center justify-center transition-all group active:scale-90 z-10"
              >
                <XMarkIcon className="w-6 h-6 group-hover:rotate-90 transition-transform duration-300" />
              </button>

              <div className="p-12 text-center space-y-8">
                <div className="w-20 h-20 bg-indigo-50 text-indigo-600 rounded-[2rem] flex items-center justify-center mx-auto shadow-sm">
                  <TableCellsIcon className="w-10 h-10" />
                </div>
                
                <div>
                  <h3 className="text-2xl font-black text-slate-800 tracking-tight uppercase italic">
                    {selectorType === 'keyword' ? '指定关键词映射列' : '指定过滤属性列'}
                  </h3>
                  <p className="text-[10px] font-bold text-slate-400 uppercase tracking-[0.2em] mt-2">请从下方已解析的表格字段中选择</p>
                </div>

                <div className="grid gap-3 max-h-[420px] overflow-y-auto pr-2 custom-scrollbar text-left">
                  {availableColumns.map(c => (
                    <button 
                      key={c} 
                      onClick={() => { 
                        if (selectorType === 'keyword') setKeywordColumn(c);
                        else {
                          setFilterColumn(c);
                          setFilterValue(''); 
                        }
                        setShowColumnSelector(false); 
                      }} 
                      className="w-full py-5 px-8 bg-slate-50 border border-slate-100 rounded-2xl font-bold text-sm text-slate-600 hover:border-indigo-400 hover:bg-indigo-50/50 hover:text-indigo-600 transition-all flex items-center justify-between group"
                    >
                       <span className="truncate">{c}</span>
                       <div className="w-8 h-8 rounded-lg bg-white border border-slate-200 flex items-center justify-center opacity-0 group-hover:opacity-100 group-hover:border-indigo-200 transition-all">
                         <TagIcon className="w-4 h-4 text-indigo-400" />
                       </div>
                    </button>
                  ))}
                </div>
              </div>
              
              {/* 底部提示 */}
              <div className="bg-slate-50 px-12 py-6 border-t border-slate-100 flex justify-center">
                <p className="text-[10px] font-black text-slate-300 uppercase tracking-widest italic">
                  Tip: 映射正确是保证 AI DNA 识别精准的前提
                </p>
              </div>
            </div>
          </div>
        )}
      </main>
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
    const newWords = inputValue.split(/[,，\n]/).map(s => s.trim()).filter(s => !!s);
    onUpdate({ keywords: [...new Set([...bank.keywords, ...newWords])] });
    setInputValue('');
  };
  return (
    <div className="bg-white rounded-[2.5rem] p-10 border border-slate-200 shadow-sm relative overflow-hidden group hover:shadow-xl transition-all border-b-8 border-b-slate-100 hover:border-b-indigo-100">
      <div className={`h-1.5 w-full absolute top-0 left-0 ${colorScheme === 'blue' ? 'bg-indigo-600' : 'bg-red-500'}`} />
      <div className="flex justify-between items-center mb-8">
         <div className="flex items-center space-x-3 text-slate-800">
            <TagIcon className={`w-5 h-5 ${colorScheme === 'blue' ? 'text-indigo-600' : 'text-red-500'}`} />
            <input value={bank.name} onChange={e => onUpdate({ name: e.target.value })} className="font-black text-xs uppercase outline-none bg-transparent" />
         </div>
         <button onClick={onRemove} className="text-slate-200 hover:text-red-500 transition-colors opacity-0 group-hover:opacity-100"><TrashIcon className="w-5 h-5" /></button>
      </div>
      <div className="flex gap-4 mb-8">
        <div className="flex-1 relative group/input">
          <input 
            value={inputValue} 
            onChange={e => setInputValue(e.target.value)} 
            onKeyDown={e => e.key === 'Enter' && add()} 
            placeholder="新增规则、数值 or IP..." 
            className="w-full px-6 py-4 bg-slate-50 border border-slate-100 rounded-2xl text-[11px] outline-none font-bold focus:bg-white focus:border-indigo-200 focus:ring-4 focus:ring-indigo-500/5 transition-all shadow-inner placeholder:text-slate-300" 
          />
        </div>
        <button 
          onClick={add} 
          className={`px-6 h-[50px] rounded-2xl text-white font-black text-[10px] uppercase tracking-widest transition-all shadow-lg active:scale-95 whitespace-nowrap shrink-0 flex items-center justify-center ${colorScheme === 'blue' ? 'bg-indigo-600 shadow-indigo-100 hover:bg-indigo-700' : 'bg-red-500 shadow-red-100 hover:bg-red-600'}`}
        >
          添加
        </button>
      </div>
      <div className="flex flex-wrap gap-2.5 min-h-[48px] max-h-48 overflow-y-auto pr-2 custom-scrollbar">
        {bank.keywords.map(kw => (
          <span key={kw} className={`px-4 py-2 rounded-xl text-[10px] font-black border transition-all flex items-center group/tag whitespace-nowrap ${colorScheme === 'blue' ? 'bg-indigo-50 border-indigo-100 text-indigo-600 hover:bg-indigo-100' : 'bg-red-50 border-red-100 text-red-600 hover:bg-red-100'}`}>
            {kw}
            <button onClick={() => onUpdate({ keywords: bank.keywords.filter(k => k !== kw) })} className="ml-2.5 opacity-30 group-hover/tag:opacity-100 transition-opacity"><XMarkIcon className="w-4 h-4" /></button>
          </span>
        ))}
      </div>
    </div>
  );
};
