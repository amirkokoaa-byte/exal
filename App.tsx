import React, { useState, useRef, useEffect } from 'react';
import { generateExcelSolution } from './services/geminiService';
import { ExcelSolution, AppStatus, HistoryItem } from './types';
import { SolutionModal } from './components/SolutionModal';
import { 
  Send, 
  Loader2, 
  FileSpreadsheet, 
  History, 
  Sparkles,
  Command,
  ArrowRight
} from 'lucide-react';
import { v4 as uuidv4 } from 'uuid';

function App() {
  const [query, setQuery] = useState('');
  const [status, setStatus] = useState<AppStatus>(AppStatus.IDLE);
  const [currentSolution, setCurrentSolution] = useState<ExcelSolution | null>(null);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [history, setHistory] = useState<HistoryItem[]>([]);
  const [errorMsg, setErrorMsg] = useState<string>('');
  
  const inputRef = useRef<HTMLTextAreaElement>(null);

  useEffect(() => {
    // Focus input on mount
    inputRef.current?.focus();
  }, []);

  const handleSubmit = async (e?: React.FormEvent) => {
    e?.preventDefault();
    if (!query.trim()) return;

    setStatus(AppStatus.LOADING);
    setErrorMsg('');

    try {
      const solution = await generateExcelSolution(query);
      setCurrentSolution(solution);
      setIsModalOpen(true);
      
      const newHistoryItem: HistoryItem = {
        id: uuidv4(),
        query: query,
        solution: solution,
        timestamp: Date.now()
      };
      
      setHistory(prev => [newHistoryItem, ...prev].slice(0, 10)); // Keep last 10
      setStatus(AppStatus.SUCCESS);
      setQuery(''); // Clear input on success
    } catch (err) {
      console.error(err);
      setStatus(AppStatus.ERROR);
      setErrorMsg(err instanceof Error ? err.message : "An unexpected error occurred");
    }
  };

  const handleKeyDown = (e: React.KeyboardEvent) => {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      handleSubmit();
    }
  };

  const openHistoryItem = (item: HistoryItem) => {
    setCurrentSolution(item.solution);
    setIsModalOpen(true);
  };

  // Sample suggestions
  const suggestions = [
    "Calculate CAGR from 2020 to 2024",
    "Extract domain from email address",
    "Sum top 5 values in column A",
    "حساب ضريبة القيمة المضافة 15%"
  ];

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans selection:bg-blue-200">
      
      {/* Background decoration */}
      <div className="fixed inset-0 z-0 pointer-events-none overflow-hidden">
        <div className="absolute -top-[20%] -left-[10%] w-[60%] h-[60%] rounded-full bg-blue-100/50 blur-3xl opacity-60"></div>
        <div className="absolute top-[40%] -right-[10%] w-[50%] h-[50%] rounded-full bg-indigo-100/50 blur-3xl opacity-60"></div>
      </div>

      <div className="relative z-10 max-w-5xl mx-auto px-4 sm:px-6 lg:px-8 py-12 flex flex-col min-h-screen">
        
        {/* Header */}
        <header className="flex flex-col items-center justify-center text-center mb-16 space-y-6">
          <div className="inline-flex items-center justify-center p-3 bg-white rounded-2xl shadow-lg shadow-blue-900/5 ring-1 ring-slate-200">
            <div className="bg-gradient-to-br from-green-600 to-green-700 text-white p-3 rounded-xl shadow-inner">
              <FileSpreadsheet className="w-8 h-8" />
            </div>
            <div className="ml-4 text-left px-2">
              <h1 className="text-2xl font-bold text-slate-800 tracking-tight">Excel Formula AI</h1>
              <p className="text-xs text-slate-500 font-medium tracking-wide uppercase">Professional Assistant</p>
            </div>
          </div>
          
          <div className="max-w-2xl mx-auto">
            <h2 className="text-4xl sm:text-5xl font-extrabold text-slate-900 tracking-tight leading-tight">
              Complex formulas, <br className="hidden sm:block" />
              <span className="text-transparent bg-clip-text bg-gradient-to-r from-blue-600 to-indigo-600">
                Solved in seconds.
              </span>
            </h2>
            <p className="mt-4 text-lg text-slate-600">
              Describe your Excel problem in English or Arabic. Get accurate verified formulas and download ready-to-use templates instantly.
            </p>
          </div>
        </header>

        {/* Main Input Area */}
        <main className="w-full max-w-3xl mx-auto">
          <div className="bg-white rounded-2xl shadow-xl shadow-blue-900/10 ring-1 ring-slate-200 p-2 transform transition-all focus-within:ring-2 focus-within:ring-blue-500/50 focus-within:shadow-2xl">
            <div className="relative">
              <textarea
                ref={inputRef}
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                onKeyDown={handleKeyDown}
                placeholder="Describe your calculation... (e.g., 'If A1 is greater than 100, multiply B1 by 0.9, otherwise keep B1')"
                className="w-full min-h-[140px] p-4 pr-16 bg-transparent text-lg text-slate-800 placeholder:text-slate-400 border-none outline-none resize-none rounded-xl"
                disabled={status === AppStatus.LOADING}
              />
              <div className="absolute bottom-3 right-3 flex items-center gap-2">
                 <div className="hidden sm:flex text-xs text-slate-400 px-2 py-1 bg-slate-100 rounded border border-slate-200 items-center gap-1">
                   <Command className="w-3 h-3" />
                   <span>Enter</span>
                 </div>
                <button
                  onClick={() => handleSubmit()}
                  disabled={!query.trim() || status === AppStatus.LOADING}
                  className={`flex items-center justify-center p-3 rounded-xl transition-all duration-200 ${
                    !query.trim() || status === AppStatus.LOADING
                      ? 'bg-slate-100 text-slate-400 cursor-not-allowed'
                      : 'bg-blue-600 text-white hover:bg-blue-700 shadow-md hover:shadow-lg active:scale-95'
                  }`}
                >
                  {status === AppStatus.LOADING ? (
                    <Loader2 className="w-6 h-6 animate-spin" />
                  ) : (
                    <Send className="w-6 h-6 ml-0.5" />
                  )}
                </button>
              </div>
            </div>
          </div>

          {/* Error Message */}
          {status === AppStatus.ERROR && (
            <div className="mt-4 p-4 bg-red-50 border border-red-200 text-red-700 rounded-xl flex items-center justify-center animate-fadeIn">
              {errorMsg}
            </div>
          )}

          {/* Suggestions */}
          {status === AppStatus.IDLE && history.length === 0 && (
            <div className="mt-12 grid grid-cols-1 sm:grid-cols-2 gap-4">
              {suggestions.map((s, i) => (
                <button 
                  key={i}
                  onClick={() => setQuery(s)}
                  className="text-left group p-4 bg-white/60 hover:bg-white border border-slate-200/60 hover:border-blue-200 rounded-xl transition-all duration-200 hover:shadow-md"
                >
                  <div className="flex items-center justify-between">
                    <span className="text-slate-700 group-hover:text-blue-700 font-medium text-sm">{s}</span>
                    <ArrowRight className="w-4 h-4 text-slate-300 group-hover:text-blue-500 transform group-hover:translate-x-1 transition-transform" />
                  </div>
                </button>
              ))}
            </div>
          )}
        </main>

        {/* History Section */}
        {history.length > 0 && (
          <section className="mt-16 w-full max-w-3xl mx-auto">
            <div className="flex items-center gap-2 mb-6 text-slate-400 uppercase tracking-wider text-xs font-bold">
              <History className="w-4 h-4" />
              <span>Recent Solutions</span>
            </div>
            <div className="grid grid-cols-1 gap-3">
              {history.map((item) => (
                <div 
                  key={item.id} 
                  onClick={() => openHistoryItem(item)}
                  className="group bg-white rounded-xl p-4 border border-slate-200 hover:border-blue-300 hover:shadow-md transition-all cursor-pointer flex items-center justify-between"
                >
                  <div className="flex-1 min-w-0">
                    <p className="text-slate-800 font-medium truncate">{item.query}</p>
                    <div className="flex items-center gap-2 mt-1">
                      <span className="inline-flex items-center px-2 py-0.5 rounded text-xs font-medium bg-slate-100 text-slate-600">
                        {item.solution.language === 'en' ? 'English' : 'Arabic'}
                      </span>
                      <code className="text-xs text-blue-600 bg-blue-50 px-2 py-0.5 rounded truncate max-w-[200px] sm:max-w-md">
                        {item.solution.formula}
                      </code>
                    </div>
                  </div>
                  <div className="text-slate-300 group-hover:text-blue-500 ml-4">
                    <Sparkles className="w-5 h-5" />
                  </div>
                </div>
              ))}
            </div>
          </section>
        )}

        {/* Footer */}
        <footer className="mt-auto py-8 text-center text-slate-400 text-sm">
          <p>© {new Date().getFullYear()} Excel Formula AI. Powered by Google Gemini.</p>
        </footer>
      </div>

      <SolutionModal 
        solution={currentSolution} 
        isOpen={isModalOpen} 
        onClose={() => setIsModalOpen(false)} 
      />
    </div>
  );
}

export default App;
