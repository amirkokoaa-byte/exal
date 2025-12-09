import React from 'react';
import { ExcelSolution } from '../types';
import { 
  X, Check, Copy, Download, Printer, AlertTriangle, 
  FileSpreadsheet, BarChart3, ListChecks, PaintBucket,
  Activity, Gauge
} from 'lucide-react';
import * as XLSX from 'xlsx';

interface SolutionModalProps {
  solution: ExcelSolution | null;
  isOpen: boolean;
  onClose: () => void;
}

export const SolutionModal: React.FC<SolutionModalProps> = ({ solution, isOpen, onClose }) => {
  const [copied, setCopied] = React.useState(false);

  if (!isOpen || !solution) return null;

  const isRTL = solution.language === 'ar';

  const handleCopy = () => {
    navigator.clipboard.writeText(solution.formula);
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  };

  const handleDownload = () => {
    const wb = XLSX.utils.book_new();
    
    // 1. Prepare Metadata Rows
    const metadataRows = [
      [solution.template.title], // A1
      [solution.template.description], // A2
      [`Formula: ${solution.formula}`], // A3
      [`Explanation: ${solution.explanation}`], // A4
      [''], // A5 (Spacing)
    ];

    // 2. Prepare Data Rows
    const dataRows = [
      solution.template.headers,
      solution.template.sampleRow,
      ...new Array(10).fill(new Array(solution.template.headers.length).fill('')) // 10 Empty rows
    ];

    const wsData = [...metadataRows, ...dataRows];
    const ws = XLSX.utils.aoa_to_sheet(wsData);

    // 3. Add Data Validation
    if (solution.validations && solution.validations.length > 0) {
      // @ts-ignore - !dataValidation is supported in sheetjs but missing in some type defs
      ws['!dataValidation'] = solution.validations.map(val => {
        // Calculate range (e.g., B7:B100)
        // Metadata is 5 rows. Headers is row 6 (index 5). Data starts row 7 (index 6).
        const colLetter = XLSX.utils.encode_col(val.targetColumnIndex);
        const range = `${colLetter}7:${colLetter}100`; 

        return {
          sqref: range,
          type: val.type,
          operator: val.type === 'list' ? undefined : 'greaterThanOrEqual', // Default fallback
          formula1: val.type === 'list' ? `"${val.formula1}"` : val.formula1,
          showInputMessage: !!val.prompt,
          promptTitle: val.promptTitle || 'Info',
          prompt: val.prompt || 'Please select a value'
        };
      });
    }

    // 4. Formatting Instructions (as a separate sheet or appended text)
    // Since we can't easily add conditional formatting/charts via community edition, we add a "Guide" sheet.
    const guideRows = [
      ['Template Guide & Instructions'],
      [''],
      ['1. Formula Usage'],
      [`   ${solution.explanation}`],
      [''],
      ['2. Data Validation'],
      ...(solution.validations?.map(v => 
        `   - Column ${solution.template.headers[v.targetColumnIndex]}: ${v.prompt || 'Restricted input'}`
      ) || ['   No specific validation rules.']),
      [''],
      ['3. Conditional Formatting Suggestions'],
      ...(solution.conditionalFormatting?.map(cf => 
        `   - Column ${solution.template.headers[cf.targetColumnIndex]}: Apply rule "${cf.condition}" with style "${cf.format}"`
      ) || ['   No specific formatting suggestions.']),
      [''],
      ['4. Recommended Chart'],
      ...(solution.chartRecommendation ? [
        `   - Type: ${solution.chartRecommendation.type}`,
        `   - Title: ${solution.chartRecommendation.title}`,
        `   - Data: Columns ${solution.chartRecommendation.dataColumns.map(i => solution.template.headers[i]).join(', ')}`,
        `   - Note: ${solution.chartRecommendation.explanation}`
      ] : ['   No specific chart recommendation.'])
    ];
    
    const wsGuide = XLSX.utils.aoa_to_sheet(guideRows);

    // Append Sheets
    XLSX.utils.book_append_sheet(wb, ws, "Template");
    XLSX.utils.book_append_sheet(wb, wsGuide, "Instructions");

    // Generate file
    XLSX.writeFile(wb, `${solution.template.title.replace(/[\s/]+/g, '_')}_Template.xlsx`);
  };

  const getComplexityColor = (level: string) => {
    switch (level) {
      case 'Simple': return 'bg-green-100 text-green-700 border-green-200';
      case 'Moderate': return 'bg-amber-100 text-amber-700 border-amber-200';
      case 'Complex': return 'bg-red-100 text-red-700 border-red-200';
      default: return 'bg-slate-100 text-slate-700 border-slate-200';
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 sm:p-6">
      <div 
        className="absolute inset-0 bg-slate-900/60 backdrop-blur-sm transition-opacity" 
        onClick={onClose}
      />
      
      <div 
        className={`relative w-full max-w-4xl bg-white rounded-2xl shadow-2xl overflow-hidden flex flex-col max-h-[90vh] ${isRTL ? 'text-right' : 'text-left'}`}
        dir={isRTL ? 'rtl' : 'ltr'}
      >
        {/* Header */}
        <div className="bg-slate-50 border-b border-slate-200 p-6 flex items-center justify-between sticky top-0 z-10">
          <div>
            <div className="flex items-center gap-3 mb-1">
              <h2 className="text-2xl font-bold text-slate-800 flex items-center gap-2">
                <FileSpreadsheet className="w-6 h-6 text-blue-600" />
                {isRTL ? 'حل معادلة إكسل' : 'Excel Formula Solution'}
              </h2>
              <span className={`px-2.5 py-0.5 rounded-full text-xs font-bold uppercase tracking-wide border ${getComplexityColor(solution.complexity)} flex items-center gap-1`}>
                <Gauge className="w-3 h-3" />
                {solution.complexity}
              </span>
            </div>
            <p className="text-sm text-slate-500">{solution.template.title}</p>
          </div>
          <button 
            onClick={onClose}
            className="p-2 hover:bg-slate-200 rounded-full transition-colors text-slate-500"
          >
            <X className="w-6 h-6" />
          </button>
        </div>

        {/* Content - Scrollable */}
        <div className="overflow-y-auto p-6 space-y-8">
          
          {/* Formula Section */}
          <div className="bg-blue-50 rounded-xl p-6 border border-blue-100 shadow-sm relative overflow-hidden">
             {/* Background Pattern */}
            <div className="absolute top-0 right-0 p-4 opacity-5">
              <Activity className="w-24 h-24 text-blue-900" />
            </div>

            <h3 className="text-sm font-semibold text-blue-800 uppercase tracking-wide mb-3 relative z-10">
              {isRTL ? 'المعادلة الموثقة' : 'Verified Formula'}
            </h3>
            <div className="flex flex-col sm:flex-row items-stretch gap-3 relative z-10">
              <code className="flex-1 bg-white border border-blue-200 text-blue-900 font-mono text-lg p-4 rounded-lg shadow-sm overflow-x-auto whitespace-nowrap">
                {solution.formula}
              </code>
              <button 
                onClick={handleCopy}
                className="flex items-center justify-center gap-2 bg-blue-600 hover:bg-blue-700 text-white px-6 py-3 rounded-lg font-medium transition-all shadow-md active:scale-95 shrink-0"
              >
                {copied ? <Check className="w-5 h-5" /> : <Copy className="w-5 h-5" />}
                <span className="hidden sm:inline">{isRTL ? 'نسخ' : 'Copy'}</span>
              </button>
            </div>
            <p className="mt-4 text-blue-800/80 text-sm leading-relaxed max-w-3xl">
              {solution.explanation}
            </p>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
            {/* Left Column: Steps & Features */}
            <div className="space-y-6">
              
              {/* Steps */}
              <div>
                <h3 className="text-lg font-bold text-slate-800 mb-4 flex items-center gap-2">
                  <span className="w-8 h-8 rounded-full bg-slate-100 text-slate-600 flex items-center justify-center text-sm font-bold border border-slate-200">1</span>
                  {isRTL ? 'خطوات التنفيذ' : 'Implementation Steps'}
                </h3>
                <ol className="space-y-3">
                  {solution.steps.map((step, idx) => (
                    <li key={idx} className="flex gap-3 text-slate-700 bg-white p-3 rounded-lg border border-slate-100 shadow-sm">
                      <span className="font-semibold text-blue-600 shrink-0">{idx + 1}.</span>
                      <span>{step}</span>
                    </li>
                  ))}
                </ol>
              </div>

              {/* Advanced Features Info */}
              {(solution.chartRecommendation || (solution.conditionalFormatting && solution.conditionalFormatting.length > 0)) && (
                <div className="bg-white rounded-xl border border-slate-200 p-5 shadow-sm space-y-4">
                  <h4 className="font-semibold text-slate-800 flex items-center gap-2">
                    <Activity className="w-4 h-4 text-indigo-500" />
                    {isRTL ? 'ميزات متقدمة' : 'Advanced Features'}
                  </h4>
                  
                  {/* Chart Recommendation */}
                  {solution.chartRecommendation && (
                    <div className="bg-indigo-50 rounded-lg p-3 border border-indigo-100">
                      <div className="flex items-center gap-2 text-indigo-800 font-medium text-sm mb-1">
                        <BarChart3 className="w-4 h-4" />
                        Recommended Chart: {solution.chartRecommendation.type}
                      </div>
                      <p className="text-xs text-indigo-600/80">{solution.chartRecommendation.explanation}</p>
                    </div>
                  )}

                  {/* Conditional Formatting */}
                  {solution.conditionalFormatting?.map((cf, i) => (
                    <div key={i} className="bg-purple-50 rounded-lg p-3 border border-purple-100 flex gap-3">
                      <PaintBucket className="w-4 h-4 text-purple-600 shrink-0 mt-0.5" />
                      <div className="text-sm">
                        <span className="block text-purple-800 font-medium">Highlight Rule for {solution.template.headers[cf.targetColumnIndex]}</span>
                        <span className="text-purple-600/80 text-xs">If {cf.condition}, apply {cf.format}</span>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>

            {/* Right Column: Preview & Download */}
            <div>
              <h3 className="text-lg font-bold text-slate-800 mb-4 flex items-center gap-2">
                <span className="w-8 h-8 rounded-full bg-slate-100 text-slate-600 flex items-center justify-center text-sm font-bold border border-slate-200">2</span>
                {isRTL ? 'معاينة القالب' : 'Template Preview'}
              </h3>
              
              <div className="bg-white border border-slate-300 rounded-lg overflow-hidden shadow-sm relative">
                {/* Excel-like Grid Header */}
                <div className="flex bg-slate-100 border-b border-slate-300 text-xs text-slate-500 font-semibold text-center select-none">
                  <div className="w-10 py-1 border-r border-slate-300 bg-slate-200"></div>
                  {solution.template.headers.map((_, i) => (
                    <div key={i} className="flex-1 py-1 border-r border-slate-300 last:border-0">
                      {String.fromCharCode(65 + i)}
                    </div>
                  ))}
                </div>

                {/* Grid Rows */}
                <div className="divide-y divide-slate-200 text-sm">
                  {/* Row 1 (Headers) */}
                  <div className="flex bg-slate-50">
                    <div className="w-10 py-2 border-r border-slate-200 bg-slate-100 text-center text-xs text-slate-500 font-semibold select-none flex items-center justify-center">1</div>
                    {solution.template.headers.map((header, i) => (
                      <div key={i} className="flex-1 px-3 py-2 font-bold text-slate-700 truncate border-r border-slate-200 last:border-0 relative">
                        {header}
                        {/* Validation Indicator */}
                        {solution.validations?.some(v => v.targetColumnIndex === i) && (
                          <div className="absolute top-0 right-0 w-2 h-2 bg-orange-400 rounded-bl" title="Has Data Validation"></div>
                        )}
                        {/* Conditional Formatting Indicator */}
                        {solution.conditionalFormatting?.some(cf => cf.targetColumnIndex === i) && (
                          <div className="absolute bottom-0 right-0 w-2 h-2 bg-purple-400 rounded-tl" title="Has Conditional Formatting"></div>
                        )}
                      </div>
                    ))}
                  </div>
                  {/* Row 2 (Sample Data) */}
                  <div className="flex bg-white group hover:bg-blue-50/30 transition-colors">
                    <div className="w-10 py-2 border-r border-slate-200 bg-slate-100 text-center text-xs text-slate-500 font-semibold select-none flex items-center justify-center">2</div>
                    {solution.template.sampleRow.map((cell, i) => (
                      <div key={i} className="flex-1 px-3 py-2 text-slate-600 truncate border-r border-slate-200 last:border-0 font-mono text-xs">
                        {cell}
                      </div>
                    ))}
                  </div>
                  {/* Empty Rows visual */}
                  {[3, 4].map((rowNum) => (
                    <div key={rowNum} className="flex bg-white">
                      <div className="w-10 py-2 border-r border-slate-200 bg-slate-100 text-center text-xs text-slate-500 font-semibold select-none flex items-center justify-center">{rowNum}</div>
                      {solution.template.headers.map((_, i) => (
                        <div key={i} className="flex-1 px-3 py-2 border-r border-slate-200 last:border-0 min-h-[36px]"></div>
                      ))}
                    </div>
                  ))}
                </div>

                {/* Legend for indicators */}
                <div className="absolute bottom-1 right-1 flex gap-2 text-[10px] text-slate-400 bg-white/80 px-2 rounded backdrop-blur-sm border border-slate-100">
                   {(solution.validations?.length || 0) > 0 && <span className="flex items-center gap-1"><span className="w-1.5 h-1.5 bg-orange-400 rounded-full"></span> Validation</span>}
                   {(solution.conditionalFormatting?.length || 0) > 0 && <span className="flex items-center gap-1"><span className="w-1.5 h-1.5 bg-purple-400 rounded-full"></span> Formatting</span>}
                </div>
              </div>

              {/* Template Metadata & Actions */}
              <div className="mt-4 bg-slate-50 rounded-lg p-4 text-sm border border-slate-200">
                <h4 className="font-semibold text-slate-700 mb-2 flex items-center gap-2">
                  <Printer className="w-4 h-4" />
                  {isRTL ? 'إعدادات الطباعة' : 'Template Settings'}
                </h4>
                <div className="grid grid-cols-2 gap-4 text-slate-600 mb-4">
                  <div>
                    <span className="text-slate-400 block text-xs">{isRTL ? 'حجم الصفحة' : 'Page Size'}</span>
                    {solution.template.printSettings.pageSize}
                  </div>
                  <div>
                    <span className="text-slate-400 block text-xs">{isRTL ? 'الاتجاه' : 'Orientation'}</span>
                    {solution.template.printSettings.orientation}
                  </div>
                </div>

                {/* Validation & Chart Badges in Download Section */}
                <div className="flex flex-wrap gap-2 mb-4">
                    {solution.validations && solution.validations.length > 0 && (
                        <span className="inline-flex items-center gap-1 px-2 py-1 rounded bg-orange-100 text-orange-700 text-xs font-medium">
                            <ListChecks className="w-3 h-3" /> Includes Dropdowns
                        </span>
                    )}
                    {solution.chartRecommendation && (
                        <span className="inline-flex items-center gap-1 px-2 py-1 rounded bg-indigo-100 text-indigo-700 text-xs font-medium">
                            <BarChart3 className="w-3 h-3" /> Chart Ready
                        </span>
                    )}
                </div>
                
                <button 
                  onClick={handleDownload}
                  className="w-full flex items-center justify-center gap-2 bg-slate-800 hover:bg-slate-900 text-white px-4 py-2.5 rounded-lg transition-colors font-medium shadow-sm active:translate-y-0.5"
                >
                  <Download className="w-4 h-4" />
                  {isRTL ? 'تحميل قالب جاهز (.xlsx)' : 'Download Enhanced Template'}
                </button>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};