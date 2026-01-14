
export interface WordBank {
  id: string;
  name: string;
  keywords: string[];
  type: 'include' | 'exclude';
}

export interface AppConfig {
  inputPath: string;
  outputPath: string;
  category: string;
  wordBanks: WordBank[];
}
