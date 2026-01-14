
import { AppConfig } from './types';

export const DEFAULT_CONFIG: AppConfig = {
  inputPath: 'keywords_raw.xlsx',
  outputPath: './output/',
  category: 'Vacuum Flask',
  wordBanks: [
    // 包含逻辑
    { id: 'inc-1', name: '分群品牌', keywords: [], type: 'include' },
    { id: 'inc-2', name: '人群', keywords: [], type: 'include' },
    { id: 'inc-3', name: '场景', keywords: [], type: 'include' },
    { id: 'inc-4', name: '容量', keywords: [], type: 'include' },
    { id: 'inc-5', name: '材质', keywords: [], type: 'include' },
    { id: 'inc-6', name: '功能', keywords: [], type: 'include' },
    // 排除逻辑
    { id: 'exc-1', name: '分群品牌', keywords: [], type: 'exclude' },
    { id: 'exc-2', name: '人群', keywords: [], type: 'exclude' },
    { id: 'exc-3', name: '场景', keywords: [], type: 'exclude' },
    { id: 'exc-4', name: '容量', keywords: [], type: 'exclude' },
    { id: 'exc-5', name: '材质', keywords: [], type: 'exclude' },
    { id: 'exc-6', name: '功能', keywords: [], type: 'exclude' },
  ]
};

export const generatePythonCode = (config: AppConfig): string => {
  const includeBanks = config.wordBanks.filter(b => b.type === 'include');
  const excludeBanks = config.wordBanks.filter(b => b.type === 'exclude');

  return `import pandas as pd
import os
import sys
import re

"""
亚马逊关键词关联度分析系统 (Pandas 实现)
类目: ${config.category}
"""

class KeywordProcessor:
    def __init__(self, input_file, output_dir="${config.outputPath}"):
        self.input_file = input_file
        self.output_dir = output_dir

    def process(self, include_banks, exclude_banks):
        print(f"[*] 读取文件: {self.input_file}")
        df = pd.read_excel(self.input_file)
        
        # 自动识别关键词列
        kw_col = next((c for c in df.columns if '关键词' in str(c) or 'Keyword' in str(c)), df.columns[0])
        df['Keyword_Clean'] = df[kw_col].astype(str).str.lower()

        # 1. 过滤否定词 (Table B)
        negative_keywords = [k.lower().strip() for b in exclude_banks for k in b['keywords'] if k.strip()]
        neg_pattern = '|'.join([re.escape(k) for k in negative_keywords])
        mask_b = df['Keyword_Clean'].str.contains(neg_pattern, case=False, na=False) if neg_pattern else pd.Series([False]*len(df))
        table_b = df[mask_b].copy()
        
        remaining_df = df[~mask_b]

        # 2. 匹配目标词 (Table A)
        positive_keywords = [k.lower().strip() for b in include_banks for k in b['keywords'] if k.strip()]
        pos_pattern = '|'.join([re.escape(k) for k in positive_keywords])
        mask_a = remaining_df['Keyword_Clean'].str.contains(pos_pattern, case=False, na=False) if pos_pattern else pd.Series([False]*len(remaining_df))
        table_a = remaining_df[mask_a].copy()

        # 3. 剩余词 (Table C)
        table_c = remaining_df[~mask_a]

        # 4. 分群逻辑
        group_results = {}
        
        # 包含分群 (基于 Table A)
        for bank in include_banks:
            name = bank['name']
            keywords = [k.lower().strip() for k in bank['keywords'] if k.strip()]
            if not keywords: continue
            pattern = '|'.join([re.escape(k) for k in keywords])
            mask_group = table_a['Keyword_Clean'].str.contains(pattern, case=False, na=False)
            if mask_group.any():
                group_results[f"Include_{name}"] = table_a[mask_group]
        
        # 拦截分群 (基于 Table B)
        for bank in exclude_banks:
            name = bank['name']
            keywords = [k.lower().strip() for k in bank['keywords'] if k.strip()]
            if not keywords: continue
            pattern = '|'.join([re.escape(k) for k in keywords])
            mask_group = table_b['Keyword_Clean'].str.contains(pattern, case=False, na=False)
            if mask_group.any():
                group_results[f"Exclude_{name}"] = table_b[mask_group]

        # 保存结果
        if not os.path.exists(self.output_dir): os.makedirs(self.output_dir)
        table_a.to_excel(os.path.join(self.output_dir, 'Table_A_Target.xlsx'), index=False)
        table_b.to_excel(os.path.join(self.output_dir, 'Table_B_Negative.xlsx'), index=False)
        table_c.to_excel(os.path.join(self.output_dir, 'Table_C_Remaining.xlsx'), index=False)
        
        for name, df_group in group_results.items():
            filename = f"Group_{name.replace(' ', '_')}.xlsx"
            df_group.to_excel(os.path.join(self.output_dir, filename), index=False)
        
        print(f"[✓] 处理完成! 目标: {len(table_a)} | 否定: {len(table_b)} | 剩余: {len(table_c)}")
        for name, df_group in group_results.items():
            print(f"    - {name}分群: {len(df_group)}")

if __name__ == "__main__":
    include_banks = ${JSON.stringify(includeBanks)}
    exclude_banks = ${JSON.stringify(excludeBanks)}
    
    processor = KeywordProcessor("${config.inputPath}")
    processor.process(include_banks, exclude_banks)
`;
};
