
import React, { useState, useRef, useEffect } from 'react';
import { 
  BookOpen, 
  Upload, 
  Loader2, 
  BookMarked,
  FileText,
  AlertCircle,
  Zap,
  Sparkles,
  RefreshCw,
  Wand2,
  ChevronDown,
  Key,
  Layers,
  User,
  Hash,
  Baseline,
  List,
  Shuffle
} from 'lucide-react';
import { EbookData, ProcessingStatus, ThemeType, AIModelConfig, TypographyConfig, PageNumberStyle } from './types';
import { geminiService, StyleVariation } from './services/geminiService';
import { downloadAsDocx } from './utils/docxExport';
import mammoth from 'mammoth';

const MODEL_PRESETS: Record<string, AIModelConfig> = {
  pro: {
    textModel: 'gemini-3-pro-preview',
    imageModel: 'gemini-3-pro-image-preview',
    name: 'Gemini 3 Pro',
    description: 'High complexity & 4K covers'
  },
  flash: {
    textModel: 'gemini-3-flash-preview',
    imageModel: 'gemini-2.5-flash-image',
    name: 'Gemini 3 Flash',
    description: 'Balanced speed & quality'
  },
  lite: {
    textModel: 'gemini-flash-lite-latest',
    imageModel: 'gemini-2.5-flash-image',
    name: 'Flash Lite',
    description: 'Ultra-fast & efficient'
  }
};

const FONT_OPTIONS = [
  { name: 'STIX Two Text', class: 'font-stix', type: 'serif' },
  { name: 'EB Garamond', class: 'font-ebgaramond', type: 'serif' },
  { name: 'Cormorant Garamond', class: 'font-cormorant', type: 'serif' },
  { name: 'Playfair Display', class: 'font-playfair', type: 'serif' },
  { name: 'Crimson Text', class: 'font-crimson', type: 'serif' },
  { name: 'Libre Baskerville', class: 'font-librebaskerville', type: 'serif' },
  { name: 'Merriweather', class: 'font-merriweather', type: 'serif' },
  { name: 'Lora', class: 'font-lora', type: 'serif' },
  { name: 'Montserrat', class: 'font-montserrat', type: 'sans' },
  { name: 'Inter', class: 'font-inter', type: 'sans' },
  { name: 'Roboto', class: 'font-roboto', type: 'sans' },
  { name: 'Open Sans', class: 'font-opensans', type: 'sans' },
  { name: 'JetBrains Mono', class: 'font-jetbrains', type: 'mono' },
  { name: 'Space Mono', class: 'font-spacemono', type: 'mono' },
];

const PAGE_NUMBER_STYLES: { label: string; value: PageNumberStyle }[] = [
  { label: 'Standard (1, 2, 3)', value: 'standard' },
  { label: 'Roman (i, ii, iii)', value: 'roman' },
  { label: 'Chapter-Page (1-1, 1-2)', value: 'chapter-page' },
  { label: 'None', value: 'none' },
];

const App: React.FC = () => {
  const [status, setStatus] = useState<ProcessingStatus>({ step: 'idle', message: '' });
  const [ebookData, setEbookData] = useState<EbookData | null>(null);
  const [originalParts, setOriginalParts] = useState<any[]>([]);
  const [selectedModelKey, setSelectedModelKey] = useState<string>('flash');
  const [showModelDropdown, setShowModelDropdown] = useState(false);
  const [isUpdating, setIsUpdating] = useState<{ cover?: boolean; content?: boolean; exporting?: boolean; styling?: boolean }>({});
  const [editorNotes, setEditorNotes] = useState('');
  const [authorOverride, setAuthorOverride] = useState('');
  
  const [typography, setTypography] = useState<TypographyConfig>({
    titleFont: 'font-stix',
    bodyFont: 'font-stix',
    titleSize: 32,
    bodySize: 18,
    pageNumberStyle: 'standard'
  });

  const [styleVariations, setStyleVariations] = useState<StyleVariation[]>([]);
  const [currentVariationIdx, setCurrentVariationIdx] = useState(-1);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const dropdownRef = useRef<HTMLDivElement>(null);

  const currentModel = MODEL_PRESETS[selectedModelKey];

  useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (dropdownRef.current && !dropdownRef.current.contains(event.target as Node)) {
        setShowModelDropdown(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  const handleSelectModel = async (key: string) => {
    setSelectedModelKey(key);
    setShowModelDropdown(false);
    
    if (key === 'pro') {
      try {
        // @ts-ignore
        const hasKey = await window.aistudio.hasSelectedApiKey();
        if (!hasKey) {
          // @ts-ignore
          await window.aistudio.openSelectKey();
        }
      } catch (err) {
        console.error("Key selection check failed", err);
      }
    }
  };

  const handleManageKey = async () => {
    try {
      // @ts-ignore
      await window.aistudio.openSelectKey();
      setShowModelDropdown(false);
    } catch (err) {
      console.error("Failed to open key selector", err);
    }
  };

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setStatus({ step: 'uploading', message: `Processing ${file.name}...` });

    try {
      let parts: any[] = [];
      if (file.type === 'application/pdf') {
        const reader = new FileReader();
        const base64 = await new Promise<string>((resolve) => {
          reader.onload = (ev) => resolve((ev.target?.result as string).split(',')[1]);
          reader.readAsDataURL(file);
        });
        parts = [{ inlineData: { data: base64, mimeType: 'application/pdf' } }];
      } 
      else if (file.name.endsWith('.docx') || file.type.includes('officedocument.wordprocessingml')) {
        const arrayBuffer = await file.arrayBuffer();
        const result = await mammoth.extractRawText({ arrayBuffer });
        parts = [{ text: result.value }];
      }
      else if (file.type.startsWith('text/') || file.name.endsWith('.txt')) {
        const text = await file.text();
        parts = [{ text }];
      } 
      else {
        throw new Error('Unsupported file type. Please upload PDF, Word, or Text files.');
      }

      setOriginalParts(parts);
      setStatus({ step: 'analyzing', message: `Analyzing with ${currentModel.name}...` });
      const data = await geminiService.analyzeAndStructureDocument(parts, currentModel.textModel);
      setEbookData(data);
      setAuthorOverride(data.author);

      setStatus({ step: 'generating_cover', message: 'Designing cover art...' });
      try {
        const cover = await geminiService.generateCover(data.title, data.genre, currentModel.imageModel);
        setEbookData(prev => prev ? { ...prev, coverUrl: cover } : null);
      } catch (err) {
        console.error("Cover generation failed", err);
      }

      setStatus({ step: 'ready', message: 'Your ebook is ready!' });
    } catch (error: any) {
      console.error(error);
      if (error.message?.includes("Requested entity was not found.")) {
        setStatus({ step: 'error', message: 'API Key issue. Ensure you have selected a valid key.' });
        // @ts-ignore
        await window.aistudio.openSelectKey();
      } else {
        setStatus({ step: 'error', message: error.message || 'Processing failed.' });
      }
    }
  };

  const handleRegenerateCover = async () => {
    if (!ebookData) return;
    setIsUpdating(prev => ({ ...prev, cover: true }));
    try {
      const cover = await geminiService.generateCover(ebookData.title, ebookData.genre, currentModel.imageModel);
      setEbookData(prev => prev ? { ...prev, coverUrl: cover } : null);
    } catch (err) {
      console.error("Cover regeneration failed", err);
    } finally {
      setIsUpdating(prev => ({ ...prev, cover: false }));
    }
  };

  const handleRefineContent = async () => {
    if (!ebookData || !originalParts.length) return;
    setIsUpdating(prev => ({ ...prev, content: true }));
    try {
      const data = await geminiService.analyzeAndStructureDocument(originalParts, currentModel.textModel, editorNotes);
      setEbookData({ ...data, coverUrl: ebookData.coverUrl, author: authorOverride || data.author });
      setEditorNotes('');
    } catch (err) {
      console.error("Content refinement failed", err);
    } finally {
      setIsUpdating(prev => ({ ...prev, content: false }));
    }
  };

  const handleAutoStyle = async () => {
    if (!ebookData) return;
    setIsUpdating(prev => ({ ...prev, styling: true }));
    try {
      const suggested = await geminiService.suggestStyling(ebookData.title, ebookData.genre, FONT_OPTIONS);
      setTypography(prev => ({ ...prev, ...suggested }));
      setCurrentVariationIdx(-1);
    } catch (err) {
      console.error("AI Styling failed", err);
    } finally {
      setIsUpdating(prev => ({ ...prev, styling: false }));
    }
  };

  const handleAIShuffle = async () => {
    if (!ebookData) return;
    
    // If we already have variations, cycle through them
    if (styleVariations.length > 0) {
      const nextIdx = (currentVariationIdx + 1) % styleVariations.length;
      setCurrentVariationIdx(nextIdx);
      setTypography(styleVariations[nextIdx]);
      return;
    }

    // Otherwise, fetch them for the first time
    setIsUpdating(prev => ({ ...prev, styling: true }));
    try {
      const variations = await geminiService.getStyleVariations(ebookData.title, ebookData.genre, FONT_OPTIONS);
      if (variations.length > 0) {
        setStyleVariations(variations);
        setCurrentVariationIdx(0);
        setTypography(variations[0]);
      }
    } catch (err) {
      console.error("AI Shuffle failed", err);
    } finally {
      setIsUpdating(prev => ({ ...prev, styling: false }));
    }
  };

  const handleExportDocx = async () => {
    if (!ebookData) return;
    setIsUpdating(prev => ({ ...prev, exporting: true }));
    try {
      await downloadAsDocx(ebookData, typography);
    } catch (err) {
      console.error("Export failed", err);
      alert("Failed to export DOCX.");
    } finally {
      setIsUpdating(prev => ({ ...prev, exporting: false }));
    }
  };

  const scrollToChapter = (idx: number) => {
    const el = document.getElementById(`chapter-${idx}`);
    if (el) el.scrollIntoView({ behavior: 'smooth' });
  };

  const toRoman = (num: number) => {
    const lookup: { [key: string]: number } = { M: 1000, CM: 900, D: 500, CD: 400, C: 100, XC: 90, L: 50, XL: 40, X: 10, IX: 9, V: 5, IV: 4, I: 1 };
    let roman = '';
    for (const i in lookup) {
      while (num >= lookup[i]) {
        roman += i;
        num -= lookup[i];
      }
    }
    return roman.toLowerCase();
  };

  const renderPageNumber = (idx: number) => {
    switch (typography.pageNumberStyle) {
      case 'standard': return idx + 1;
      case 'roman': return toRoman(idx + 1);
      case 'chapter-page': return `Ch ${idx + 1}`;
      case 'none': return '';
      default: return idx + 1;
    }
  };

  return (
    <div className="min-h-screen flex flex-col">
      <header className="bg-white border-b border-slate-200 sticky top-0 z-50 px-4 print:hidden">
        <div className="max-w-7xl mx-auto h-16 flex items-center justify-between gap-4">
          <div className="flex items-center gap-2 cursor-pointer shrink-0" onClick={() => window.location.reload()}>
            <div className="bg-indigo-600 p-2 rounded-lg">
              <BookOpen className="text-white w-5 h-5" />
            </div>
            <h1 className="text-lg font-bold tracking-tight hidden sm:block">Ebookify AI</h1>
          </div>
          
          <div className="flex items-center gap-3">
            <div className="relative" ref={dropdownRef}>
              <button 
                onClick={() => setShowModelDropdown(!showModelDropdown)}
                className="flex items-center gap-2 px-3 py-2 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 transition-all text-sm font-medium text-slate-700"
              >
                {selectedModelKey === 'pro' ? <Sparkles className="w-4 h-4 text-indigo-500" /> : <Zap className="w-4 h-4 text-amber-500" />}
                <span className="hidden md:inline">{currentModel.name}</span>
                <ChevronDown className={`w-4 h-4 transition-transform ${showModelDropdown ? 'rotate-180' : ''}`} />
              </button>

              {showModelDropdown && (
                <div className="absolute right-0 mt-2 w-72 bg-white rounded-2xl shadow-2xl border border-slate-100 overflow-hidden animate-in fade-in slide-in-from-top-2 duration-200 z-[100]">
                  <div className="p-3 bg-slate-50 border-b border-slate-100">
                    <span className="text-[10px] font-bold text-slate-400 uppercase tracking-widest px-2">Select Engine</span>
                  </div>
                  <div className="p-2 space-y-1">
                    {Object.entries(MODEL_PRESETS).map(([key, config]) => (
                      <button 
                        key={key}
                        onClick={() => handleSelectModel(key)}
                        className={`w-full flex items-start gap-3 p-3 rounded-xl text-left transition-all ${selectedModelKey === key ? 'bg-indigo-50 text-indigo-700' : 'hover:bg-slate-50 text-slate-600'}`}
                      >
                        <div className={`mt-0.5 p-2 rounded-lg ${selectedModelKey === key ? 'bg-indigo-600 text-white' : 'bg-slate-100 text-slate-500'}`}>
                           {key === 'pro' ? <Sparkles className="w-4 h-4" /> : key === 'flash' ? <Zap className="w-4 h-4" /> : <Layers className="w-4 h-4" />}
                        </div>
                        <div>
                          <div className="font-bold text-sm">{config.name}</div>
                          <div className="text-[11px] opacity-70">{config.description}</div>
                        </div>
                      </button>
                    ))}
                  </div>
                  <div className="p-2 border-t border-slate-100">
                    <button 
                      onClick={handleManageKey}
                      className="w-full flex items-center gap-3 p-3 rounded-xl text-left hover:bg-slate-50 text-slate-600 transition-all"
                    >
                      <div className="p-2 rounded-lg bg-slate-100 text-slate-500">
                        <Key className="w-4 h-4" />
                      </div>
                      <div>
                        <div className="font-bold text-sm">Manage API Key</div>
                        <div className="text-[11px] opacity-70">Use custom project credentials</div>
                      </div>
                    </button>
                  </div>
                </div>
              )}
            </div>

            <div className="h-6 w-px bg-slate-200 mx-1 hidden sm:block"></div>

            {ebookData ? (
              <button 
                onClick={handleExportDocx} 
                disabled={isUpdating.exporting}
                className="flex items-center gap-2 bg-indigo-600 text-white px-4 py-2 rounded-lg hover:bg-indigo-700 transition-colors shadow-sm font-medium disabled:opacity-70"
              >
                {isUpdating.exporting ? <Loader2 className="w-4 h-4 animate-spin" /> : <FileText className="w-4 h-4" />}
                <span className="hidden sm:inline">Download DOCX</span>
                <span className="sm:hidden text-xs">DOCX</span>
              </button>
            ) : (
              status.step === 'idle' && (
                <button onClick={() => fileInputRef.current?.click()} className="flex items-center gap-2 bg-indigo-600 text-white px-4 py-2 rounded-lg hover:bg-indigo-700 transition-colors shadow-sm font-medium">
                  <Upload className="w-4 h-4" />
                  <span>Upload</span>
                </button>
              )
            )}
          </div>
        </div>
      </header>

      <main className="flex-1 flex flex-col items-center justify-center relative">
        <input type="file" ref={fileInputRef} className="hidden" accept=".pdf,.docx,.txt" onChange={handleFileUpload} />

        {status.step === 'idle' && !ebookData && (
          <div className="max-w-3xl w-full px-4 text-center py-20 animate-in fade-in duration-500">
            <div className="mb-10 relative inline-block">
               <div className="absolute -inset-4 bg-indigo-500/10 blur-3xl rounded-full animate-pulse"></div>
               <div className="relative bg-white p-8 rounded-[2.5rem] shadow-xl border border-indigo-50 text-indigo-600">
                 <BookMarked className="w-16 h-16" />
               </div>
            </div>
            
            <h2 className="text-5xl font-extrabold text-slate-900 mb-6 tracking-tight">
              Transform your notes into <span className="text-indigo-600">Professional Books</span>
            </h2>
            <p className="text-xl text-slate-500 mb-12 leading-relaxed max-w-xl mx-auto">
              Professional ebook formatting powered by Gemini AI. Upload your content and get a structured, styled book ready for publication.
            </p>

            <div 
              onClick={() => fileInputRef.current?.click()}
              className="max-w-md mx-auto border-2 border-dashed border-slate-200 rounded-[2rem] p-10 hover:border-indigo-400 hover:bg-indigo-50/30 cursor-pointer transition-all group active:scale-95"
            >
              <div className="flex flex-col items-center">
                <div className="bg-white p-4 rounded-2xl shadow-sm border border-slate-100 mb-4 group-hover:scale-110 transition-transform">
                  <Upload className="w-8 h-8 text-indigo-500" />
                </div>
                <span className="text-lg font-bold text-slate-700">Ready to transform?</span>
                <span className="text-sm text-slate-400 mt-2">Drop your PDF, Word, or TXT here</span>
              </div>
            </div>
          </div>
        )}

        {status.step !== 'idle' && status.step !== 'ready' && status.step !== 'error' && (
          <div className="flex flex-col items-center gap-6 animate-in fade-in zoom-in duration-300">
            <div className="relative">
               <Loader2 className="w-20 h-20 text-indigo-600 animate-spin" />
               <div className="absolute inset-0 flex items-center justify-center">
                 <div className="w-10 h-10 bg-indigo-50 rounded-full"></div>
               </div>
            </div>
            <div className="text-center">
              <h3 className="text-2xl font-bold text-slate-800 tracking-tight uppercase">{status.step.replace('_', ' ')}</h3>
              <p className="text-slate-500 mt-2 font-medium">{status.message}</p>
            </div>
          </div>
        )}

        {status.step === 'error' && (
          <div className="flex flex-col items-center gap-6 max-w-md text-center px-4 animate-in slide-in-from-bottom-4">
            <div className="bg-red-50 p-6 rounded-full text-red-600 border border-red-100 shadow-sm"><AlertCircle className="w-12 h-12" /></div>
            <div>
              <h3 className="text-2xl font-bold text-slate-900">Processing Error</h3>
              <p className="text-slate-500 mt-3 leading-relaxed">{status.message}</p>
            </div>
            <button 
              onClick={() => { setStatus({ step: 'idle', message: '' }); setEbookData(null); }} 
              className="bg-slate-900 text-white px-10 py-3 rounded-2xl font-bold hover:bg-slate-800 transition-all shadow-lg"
            >
              Try Again
            </button>
          </div>
        )}

        {ebookData && (
          <div className="w-full max-w-7xl mx-auto px-4 py-8 flex flex-col lg:flex-row gap-8 items-start animate-in fade-in slide-in-from-bottom-4 duration-700 relative">
            <aside className="w-full lg:w-80 space-y-6 lg:sticky lg:top-20 lg:max-h-[calc(100vh-6rem)] lg:overflow-y-auto pr-2 print:hidden scrollbar-thin scrollbar-thumb-slate-200">
              <div className="bg-white p-6 rounded-3xl shadow-sm border border-slate-200">
                <h4 className="text-[10px] font-bold uppercase tracking-widest text-slate-400 mb-5 flex items-center gap-2">
                  <Baseline className="w-3.5 h-3.5" /> Typography & Style
                </h4>
                
                <div className="space-y-5">
                  <div className="grid grid-cols-2 gap-2">
                    <button 
                      onClick={handleAutoStyle}
                      disabled={isUpdating.styling}
                      title="AI chooses the perfect font based on your genre"
                      className="flex flex-col items-center justify-center gap-1.5 p-3 rounded-2xl bg-indigo-50 border border-indigo-100 text-indigo-700 hover:bg-indigo-100 transition-all group disabled:opacity-50"
                    >
                      {isUpdating.styling ? <Loader2 className="w-4 h-4 animate-spin" /> : <Sparkles className="w-4 h-4 group-hover:scale-110 transition-transform" />}
                      <span className="text-[10px] font-bold uppercase tracking-tight">Magic Style</span>
                    </button>
                    <button 
                      onClick={handleAIShuffle}
                      disabled={isUpdating.styling}
                      title="Cycle through AI-curated themes"
                      className="flex flex-col items-center justify-center gap-1.5 p-3 rounded-2xl bg-slate-50 border border-slate-100 text-slate-700 hover:bg-slate-100 transition-all group disabled:opacity-50"
                    >
                      {isUpdating.styling ? <Loader2 className="w-4 h-4 animate-spin" /> : <Shuffle className="w-4 h-4 group-hover:rotate-12 transition-transform" />}
                      <span className="text-[10px] font-bold uppercase tracking-tight">{styleVariations.length > 0 ? 'Next Look' : 'AI Shuffle'}</span>
                    </button>
                  </div>

                  {currentVariationIdx >= 0 && (
                    <div className="px-3 py-1 bg-indigo-600/10 rounded-lg border border-indigo-200">
                      <p className="text-[9px] font-bold text-indigo-600 uppercase text-center tracking-widest leading-tight">
                        {styleVariations[currentVariationIdx].themeName}
                      </p>
                    </div>
                  )}

                  <div className="h-px bg-slate-100"></div>

                  <div>
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-2 block">Chapter Font</label>
                    <select 
                      value={typography.titleFont}
                      onChange={(e) => {
                        setTypography(prev => ({ ...prev, titleFont: e.target.value }));
                        setCurrentVariationIdx(-1);
                      }}
                      className="w-full p-2.5 text-xs bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-indigo-500"
                    >
                      {FONT_OPTIONS.map(f => (
                        <option key={f.class} value={f.class}>{f.name}</option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-2 block">Body Text Font</label>
                    <select 
                      value={typography.bodyFont}
                      onChange={(e) => {
                        setTypography(prev => ({ ...prev, bodyFont: e.target.value }));
                        setCurrentVariationIdx(-1);
                      }}
                      className="w-full p-2.5 text-xs bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-indigo-500"
                    >
                      {FONT_OPTIONS.map(f => (
                        <option key={f.class} value={f.class}>{f.name}</option>
                      ))}
                    </select>
                  </div>

                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-2 block">Header Size</label>
                      <input 
                        type="number" 
                        value={typography.titleSize}
                        onChange={(e) => setTypography(prev => ({ ...prev, titleSize: parseInt(e.target.value) }))}
                        className="w-full p-2.5 text-xs bg-slate-50 border border-slate-200 rounded-xl outline-none"
                      />
                    </div>
                    <div>
                      <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-2 block">Body Size</label>
                      <input 
                        type="number" 
                        value={typography.bodySize}
                        onChange={(e) => setTypography(prev => ({ ...prev, bodySize: parseInt(e.target.value) }))}
                        className="w-full p-2.5 text-xs bg-slate-50 border border-slate-200 rounded-xl outline-none"
                      />
                    </div>
                  </div>

                  <div>
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-2 block flex items-center gap-2">
                      <Hash className="w-3 h-3" /> Page Numbering
                    </label>
                    <select 
                      value={typography.pageNumberStyle}
                      onChange={(e) => setTypography(prev => ({ ...prev, pageNumberStyle: e.target.value as PageNumberStyle }))}
                      className="w-full p-2.5 text-xs bg-slate-50 border border-slate-200 rounded-xl outline-none focus:ring-2 focus:ring-indigo-500"
                    >
                      {PAGE_NUMBER_STYLES.map(s => (
                        <option key={s.value} value={s.value}>{s.label}</option>
                      ))}
                    </select>
                  </div>
                </div>
              </div>

              <div className="bg-white p-6 rounded-3xl shadow-sm border border-slate-200">
                <h4 className="text-[10px] font-bold uppercase tracking-widest text-slate-400 mb-5 flex items-center gap-2">
                  <Wand2 className="w-3.5 h-3.5" /> AI Editor
                </h4>
                
                <div className="space-y-4">
                  <div>
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-2 block flex items-center gap-2">
                      <User className="w-3 h-3" /> Author Name
                    </label>
                    <input 
                      type="text" 
                      value={authorOverride}
                      onChange={(e) => setAuthorOverride(e.target.value)}
                      placeholder="Enter author..."
                      className="w-full p-3 text-sm border border-slate-200 rounded-xl focus:ring-4 focus:ring-indigo-500/10 focus:border-indigo-500 outline-none transition-all"
                    />
                  </div>

                  <button 
                    onClick={handleRegenerateCover}
                    disabled={isUpdating.cover}
                    className="w-full flex items-center justify-center gap-2 bg-slate-50 border border-slate-200 text-slate-700 py-3.5 rounded-2xl hover:bg-slate-100 transition-all font-bold text-sm disabled:opacity-50"
                  >
                    {isUpdating.cover ? <Loader2 className="w-4 h-4 animate-spin" /> : <RefreshCw className="w-4 h-4" />}
                    <span>Update Cover Art</span>
                  </button>
                  
                  <div className="pt-2">
                    <label className="text-[10px] font-bold text-slate-400 uppercase tracking-widest mb-2 block">Editing Instructions</label>
                    <textarea 
                      value={editorNotes}
                      onChange={(e) => setEditorNotes(e.target.value)}
                      placeholder="e.g. 'Make the tone more formal'..."
                      className="w-full h-24 p-4 text-sm border border-slate-200 rounded-2xl focus:ring-4 focus:ring-indigo-500/10 focus:border-indigo-500 mb-4 resize-none outline-none transition-all placeholder:text-slate-300"
                    />
                    <button 
                      onClick={handleRefineContent}
                      disabled={isUpdating.content}
                      className="w-full flex items-center justify-center gap-2 bg-indigo-600 text-white py-4 rounded-2xl hover:bg-indigo-700 transition-all font-bold shadow-xl shadow-indigo-100 disabled:opacity-50 text-sm"
                    >
                      {isUpdating.content ? <Loader2 className="w-4 h-4 animate-spin" /> : <Sparkles className="w-4 h-4" />}
                      <span>Refine Manuscript</span>
                    </button>
                  </div>
                </div>
              </div>
            </aside>

            <div className={`flex-1 shadow-2xl rounded-sm min-h-[1200px] overflow-hidden bg-white transition-all duration-700 print:shadow-none print:m-0 relative book-container`}>
              {(isUpdating.cover || isUpdating.content || isUpdating.styling) && (
                <div className="absolute inset-0 z-[60] bg-white/80 backdrop-blur-md flex items-center justify-center print:hidden">
                  <div className="bg-white p-10 rounded-[2.5rem] shadow-2xl flex flex-col items-center gap-5 border border-slate-100 animate-in zoom-in duration-300 text-center max-w-sm">
                    <div className="relative">
                      <div className="absolute inset-0 blur-xl bg-indigo-500/20 animate-pulse rounded-full"></div>
                      <Loader2 className="relative w-12 h-12 text-indigo-600 animate-spin" />
                    </div>
                    <p className="font-bold text-slate-900 tracking-tight">
                      {isUpdating.styling ? "AI is curating your perfect look..." : "Syncing Manuscript Changes..."}
                    </p>
                  </div>
                </div>
              )}

              {/* 1. Cover Page */}
              <div className="min-h-[1000px] flex flex-col items-center justify-center p-12 text-center relative overflow-hidden break-after-page">
                {ebookData.coverUrl && (
                  <div className="absolute inset-0 opacity-10 blur-3xl scale-150">
                    <img src={ebookData.coverUrl} className="w-full h-full object-cover" />
                  </div>
                )}
                
                <div className="relative z-10 w-full max-w-lg">
                  {ebookData.coverUrl && (
                    <div className="relative inline-block mb-16">
                      <img src={ebookData.coverUrl} className="w-full aspect-[3/4] object-cover rounded-[1rem] shadow-[0_50px_100px_-20px_rgba(0,0,0,0.5)] border-8 border-white mx-auto" alt="Book Cover" />
                    </div>
                  )}
                  <h1 className={`text-6xl md:text-7xl font-bold mb-8 text-slate-900 leading-tight ${typography.titleFont}`}>
                    {ebookData.title}
                  </h1>
                  <div className="w-20 h-1.5 bg-indigo-600 mx-auto mb-8 rounded-full"></div>
                  <p className="text-2xl font-medium text-slate-700 tracking-[0.4em] uppercase">
                    {authorOverride || ebookData.author}
                  </p>
                  <div className="mt-12 inline-block px-6 py-2 bg-slate-100 rounded-full text-slate-500 text-[10px] font-bold uppercase tracking-widest italic">
                    {ebookData.genre}
                  </div>
                </div>
              </div>

              {/* 2. Introduction Page */}
              <div className="min-h-screen p-16 md:p-32 flex flex-col justify-center break-after-page bg-white relative">
                <div className="max-w-3xl mx-auto">
                   <h2 className="text-[10px] font-bold tracking-[0.4em] uppercase text-indigo-500 mb-10 pb-3 border-b-2 border-indigo-100 inline-block">Introduction</h2>
                   <p className={`leading-[1.7] text-slate-700 italic first-letter:text-7xl first-letter:font-bold first-letter:float-left first-letter:mr-4 first-letter:mt-2 first-letter:text-indigo-600 ${typography.bodyFont}`} style={{ fontSize: typography.bodySize }}>
                     {ebookData.synopsis}
                   </p>
                </div>
                {typography.pageNumberStyle !== 'none' && (
                  <div className="absolute bottom-10 left-0 right-0 text-center text-[10px] text-slate-300 tracking-widest">
                    {typography.pageNumberStyle === 'roman' ? 'i' : '1'}
                  </div>
                )}
              </div>

              {/* 3. Table of Contents Page */}
              <div className="min-h-screen p-16 md:p-32 break-after-page bg-white relative">
                <div className="max-w-3xl mx-auto">
                  <div className="text-center mb-20">
                    <List className="w-8 h-8 text-indigo-600 mx-auto mb-4" />
                    <h2 className={`text-4xl font-bold text-slate-900 ${typography.titleFont}`}>Table of Contents</h2>
                    <div className="w-12 h-0.5 bg-slate-200 mx-auto mt-6"></div>
                  </div>
                  <div className="space-y-6">
                    {ebookData.chapters.map((chapter, idx) => (
                      <div 
                        key={idx} 
                        onClick={() => scrollToChapter(idx)}
                        className="group flex items-center gap-4 cursor-pointer hover:text-indigo-600 transition-colors"
                      >
                        <span className="text-[10px] font-bold text-slate-300 group-hover:text-indigo-300 transition-colors">0{idx + 1}</span>
                        <span className={`text-xl font-medium text-slate-700 group-hover:translate-x-1 transition-transform ${typography.bodyFont}`}>{chapter.title}</span>
                        <div className="flex-1 border-b border-dashed border-slate-100"></div>
                        <span className="text-[10px] font-bold text-slate-300">{idx + 2}</span>
                      </div>
                    ))}
                  </div>
                </div>
                {typography.pageNumberStyle !== 'none' && (
                  <div className="absolute bottom-10 left-0 right-0 text-center text-[10px] text-slate-300 tracking-widest">
                    {typography.pageNumberStyle === 'roman' ? 'ii' : '2'}
                  </div>
                )}
              </div>

              {/* 4. Chapters Content */}
              <div className="p-16 md:p-32 space-y-48 max-w-5xl mx-auto bg-white">
                {ebookData.chapters.map((chapter, idx) => (
                  <section key={idx} id={`chapter-${idx}`} className="chapter-section break-before-page relative">
                    <div className="mb-20 text-center">
                      <p className="text-slate-400 font-bold tracking-[0.5em] uppercase text-[10px] mb-4">Chapter 0{idx + 1}</p>
                      <h2 className={`font-bold text-slate-900 leading-tight tracking-widest uppercase ${typography.titleFont}`} style={{ fontSize: typography.titleSize }}>
                        {chapter.title}
                      </h2>
                      <div className="h-0.5 w-16 bg-slate-100 mx-auto mt-8"></div>
                    </div>
                    <div className={`max-w-none text-slate-800 ${typography.bodyFont}`} style={{ fontSize: typography.bodySize }}>
                      {chapter.content.split('\n\n').map((para, pIdx) => (
                        <p key={pIdx} className="mb-8 leading-[1.8] text-justify hyphens-auto font-light">
                          {para}
                        </p>
                      ))}
                    </div>
                    {typography.pageNumberStyle !== 'none' && (
                      <div className="pt-20 text-center text-[10px] text-slate-300 tracking-widest">
                        {renderPageNumber(idx + 2)}
                      </div>
                    )}
                  </section>
                ))}
              </div>

              <footer className="p-20 text-center text-slate-400 text-[10px] border-t border-slate-50 bg-white break-before-page">
                <div className="w-16 h-px bg-slate-100 mx-auto mb-10"></div>
                <p className="font-bold tracking-widest uppercase mb-2">© {new Date().getFullYear()} {authorOverride || ebookData.author}</p>
                <p className="opacity-40 font-medium tracking-tight">Ebookify AI Production</p>
              </footer>
            </div>
          </div>
        )}
      </main>

      <style>{`
        .book-container { counter-reset: page; }
        .scrollbar-thin::-webkit-scrollbar { width: 4px; }
        .scrollbar-thin::-webkit-scrollbar-track { background: transparent; }
        .scrollbar-thin::-webkit-scrollbar-thumb { background: #e2e8f0; border-radius: 20px; }
        @media print {
          .book-container { width: 100% !important; margin: 0 !important; padding: 0 !important; }
          .chapter-section { page-break-before: always; padding: 20mm !important; }
          aside { display: none !important; }
        }
      `}</style>
    </div>
  );
};

export default App;
