export enum AppStatus {
  IDLE = 'IDLE',
  LOADING = 'LOADING',
  SUCCESS = 'SUCCESS',
  ERROR = 'ERROR'
}

export interface TemplateData {
  title: string;
  description: string;
  headers: string[];
  sampleRow: string[];
  printSettings: {
    orientation: 'Portrait' | 'Landscape';
    pageSize: 'A4' | 'Legal';
  };
}

export interface DataValidation {
  targetColumnIndex: number; // 0 for A, 1 for B, etc. relative to the template headers
  type: 'list' | 'whole' | 'decimal' | 'date';
  formula1: string; // e.g., "Option1,Option2" or "0"
  formula2?: string;
  allowBlank?: boolean;
  promptTitle?: string;
  prompt?: string;
}

export interface ChartRecommendation {
  type: 'Column' | 'Line' | 'Pie' | 'Bar';
  title: string;
  dataColumns: number[]; // Indices of columns to include
  explanation: string;
}

export interface ConditionalFormattingRule {
  targetColumnIndex: number;
  condition: string; // e.g., "Greater than 100"
  format: string; // e.g., "Red Text, Green Background"
}

export interface ExcelSolution {
  formula: string;
  explanation: string;
  steps: string[];
  language: 'en' | 'ar';
  template: TemplateData;
  warnings?: string[];
  complexity: 'Simple' | 'Moderate' | 'Complex';
  chartRecommendation?: ChartRecommendation;
  validations?: DataValidation[];
  conditionalFormatting?: ConditionalFormattingRule[];
}

export interface HistoryItem {
  id: string;
  query: string;
  solution: ExcelSolution;
  timestamp: number;
}