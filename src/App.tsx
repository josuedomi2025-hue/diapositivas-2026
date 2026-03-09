/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useRef } from 'react';
import { 
  Play, 
  Plus, 
  Image as ImageIcon, 
  FileText, 
  ChevronLeft, 
  ChevronRight, 
  Loader2, 
  Download, 
  Upload,
  Presentation as PresentationIcon,
  X,
  BookOpen,
  Sparkles,
  Search,
  Printer,
  Save,
  FileImage,
  FileBarChart,
  RefreshCw
} from 'lucide-react';
import Markdown from 'react-markdown';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';
import { Slide } from './types';
import { generateSlidesFromSyllabus, generateSlideImage } from './services/gemini';
import pptxgen from "pptxgenjs";
import * as htmlToImage from 'html-to-image';
import { jsPDF } from "jspdf";

function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

export default function App() {
  const [syllabus, setSyllabus] = useState('');
  const [slides, setSlides] = useState<Slide[]>([]);
  const [currentSlideIndex, setCurrentSlideIndex] = useState(0);
  const [isLoading, setIsLoading] = useState(false);
  const [isPresenting, setIsPresenting] = useState(false);
  const [generatingImages, setGeneratingImages] = useState<Record<string, boolean>>({});
  const [saveStatus, setSaveStatus] = useState<'idle' | 'saving' | 'saved'>('idle');
  const fileInputRef = useRef<HTMLInputElement>(null);
  const projectFileInputRef = useRef<HTMLInputElement>(null);
  const slideRef = useRef<HTMLDivElement>(null);

  // Global Error Handler
  useEffect(() => {
    const handleError = (event: ErrorEvent) => {
      console.error("Global Error Caught:", event.error);
      alert("Se ha producido un error crítico. Por favor, revisa la consola o recarga la página. Error: " + event.message);
    };
    window.addEventListener('error', handleError);
    return () => window.removeEventListener('error', handleError);
  }, []);

  // Persistence: Load from localStorage on mount
  useEffect(() => {
    const savedSlides = localStorage.getItem('scislide_current_slides');
    if (savedSlides) {
      try {
        const parsed = JSON.parse(savedSlides);
        if (Array.isArray(parsed)) {
          // Basic validation to ensure slides have required properties
          const validSlides = parsed.filter(s => s && typeof s === 'object' && s.title && s.id);
          setSlides(validSlides);
        }
      } catch (e) {
        console.error("Error loading saved slides", e);
        localStorage.removeItem('scislide_current_slides');
      }
    }
  }, []);

  // Persistence: Save to localStorage when slides change
  useEffect(() => {
    if (slides && slides.length > 0) {
      try {
        setSaveStatus('saving');
        localStorage.setItem('scislide_current_slides', JSON.stringify(slides));
        const timer = setTimeout(() => setSaveStatus('saved'), 500);
        const timer2 = setTimeout(() => setSaveStatus('idle'), 2000);
        return () => {
          clearTimeout(timer);
          clearTimeout(timer2);
        };
      } catch (e) {
        console.error("Error saving to localStorage", e);
        setSaveStatus('idle');
      }
    }
  }, [slides]);

  const handleNewPresentation = () => {
    if (confirm("¿Estás seguro de que quieres empezar una nueva presentación? Se perderán los cambios no guardados.")) {
      setSlides([]);
      setSyllabus('');
      setCurrentSlideIndex(0);
    }
  };

  const handleExportJSON = () => {
    const dataStr = JSON.stringify({ title: "Presentación SciSlide", slides }, null, 2);
    const dataUri = 'data:application/json;charset=utf-8,'+ encodeURIComponent(dataStr);
    const exportFileDefaultName = 'scislide-presentation.json';
    const linkElement = document.createElement('a');
    linkElement.setAttribute('href', dataUri);
    linkElement.setAttribute('download', exportFileDefaultName);
    linkElement.click();
  };

  const handleImportJSON = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const json = JSON.parse(e.target?.result as string);
        if (json.slides && Array.isArray(json.slides)) {
          setSlides(json.slides);
          setCurrentSlideIndex(0);
        } else {
          alert("El archivo JSON no tiene el formato correcto.");
        }
      } catch (err) {
        alert("Error al leer el archivo JSON.");
      }
    };
    reader.readAsText(file);
  };

  const handlePrint = () => {
    window.print();
  };

  const handleLoadProject = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const content = event.target?.result as string;
        const data = JSON.parse(content);
        if (Array.isArray(data)) {
          setSlides(data);
          setCurrentSlideIndex(0);
          alert("Proyecto cargado con éxito.");
        }
      } catch (error) {
        alert("Error al cargar el archivo de proyecto.");
      }
    };
    reader.readAsText(file);
  };

  const handleSaveProject = () => {
    if (slides.length === 0) return;
    const dataStr = JSON.stringify(slides, null, 2);
    const dataUri = 'data:application/json;charset=utf-8,'+ encodeURIComponent(dataStr);
    
    const exportFileDefaultName = `proyecto_scislide_${new Date().toISOString().slice(0,10)}.json`;
    
    const linkElement = document.createElement('a');
    linkElement.setAttribute('href', dataUri);
    linkElement.setAttribute('download', exportFileDefaultName);
    linkElement.click();
  };

  const handleExportPPTX = async () => {
    if (slides.length === 0) return;
    const pres = new pptxgen();
    
    slides.forEach((slide, index) => {
      const pptSlide = pres.addSlide();
      pptSlide.background = { color: "050505" };
      
      // Title
      pptSlide.addText(slide.title, {
        x: 0.5, y: 0.5, w: "90%", h: 1,
        fontSize: 32, color: "FFFFFF", bold: true,
        fontFace: "Arial", align: "center"
      });
      
      // Content
      pptSlide.addText(slide.content.replace(/\*\*/g, ""), {
        x: 0.5, y: 1.5, w: "45%", h: 4,
        fontSize: 18, color: "E7E5E4",
        fontFace: "Arial", align: "left", bullet: true
      });

      // Image (if exists)
      if (slide.imageUrl) {
        pptSlide.addImage({
          path: slide.imageUrl,
          x: 5.5, y: 1.5, w: 4, h: 4
        });
      }
    });

    pres.writeFile({ fileName: `Presentacion_SciSlide_${new Date().toISOString().slice(0,10)}.pptx` });
  };

  const handleExportImage = async (quality: 'standard' | 'high') => {
    if (!slideRef.current) return;
    
    const scale = quality === 'high' ? 4 : 2;
    try {
      const dataUrl = await htmlToImage.toPng(slideRef.current, {
        pixelRatio: scale,
        backgroundColor: '#050505'
      });
      
      const link = document.createElement('a');
      link.download = `Slide_${currentSlideIndex + 1}_${quality}.png`;
      link.href = dataUrl;
      link.click();
    } catch (err) {
      console.error('Error exporting image:', err);
    }
  };

  const handleGenerate = async () => {
    if (!syllabus.trim()) return;
    
    // Check if API key is available
    if (!process.env.GEMINI_API_KEY) {
      alert("La API Key de Gemini no está configurada. Por favor, asegúrate de que esté configurada en el entorno.");
      return;
    }

    setIsLoading(true);
    try {
      console.log("Iniciando generación con temario:", syllabus.substring(0, 50) + "...");
      const generatedSlides = await generateSlidesFromSyllabus(syllabus);
      console.log("Generación exitosa:", generatedSlides.length, "diapositivas");
      setSlides(generatedSlides);
      setCurrentSlideIndex(0);
    } catch (error: any) {
      console.error("Error detallado en handleGenerate:", error);
      alert(`Error al generar: ${error.message || "Error desconocido"}. Verifica tu conexión o la clave de API.`);
    } finally {
      setIsLoading(false);
    }
  };

  const handleGenerateImage = async (slideId: string) => {
    const slide = slides.find(s => s.id === slideId);
    if (!slide) return;

    setGeneratingImages(prev => ({ ...prev, [slideId]: true }));
    try {
      const imageUrl = await generateSlideImage(slide.imagePrompt);
      setSlides(prev => prev.map(s => s.id === slideId ? { ...s, imageUrl } : s));
    } catch (error) {
      console.error("Error generating image:", error);
      alert(`No se pudo generar la imagen. Error: ${error instanceof Error ? error.message : 'Error desconocido'}`);
    } finally {
      setGeneratingImages(prev => ({ ...prev, [slideId]: false }));
    }
  };

  const nextSlide = () => {
    if (currentSlideIndex < slides.length) {
      setCurrentSlideIndex(prev => prev + 1);
    }
  };

  const prevSlide = () => {
    if (currentSlideIndex > 0) {
      setCurrentSlideIndex(prev => prev - 1);
    }
  };

  // Keyboard navigation for presentation
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (isPresenting) {
        if (e.key === 'ArrowRight' || e.key === ' ') nextSlide();
        if (e.key === 'ArrowLeft') prevSlide();
        if (e.key === 'Escape') setIsPresenting(false);
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isPresenting, currentSlideIndex, slides.length]);

  // Collect all references for the final slide
  const allReferences = React.useMemo(() => {
    if (!slides || !Array.isArray(slides)) return [];
    try {
      return Array.from(new Set(slides.flatMap(s => (s?.doiList || []).map(d => d?.citation || '')))).filter(Boolean);
    } catch (e) {
      console.error("Error calculating references", e);
      return [];
    }
  }, [slides]);

  console.log("App rendering", { slidesCount: slides?.length, isPresenting, currentSlideIndex });

  return (
    <div className="min-h-screen bg-[#F5F5F4] text-[#1C1917] font-sans selection:bg-emerald-100 selection:text-emerald-900">
      <div className="fixed top-0 left-0 z-[9999] bg-red-600 text-white px-2 py-1 text-[10px] font-bold">SCISLIDE_DEBUG_V1</div>
      {/* Header */}
      <header className="h-16 border-b border-stone-200 bg-white/70 backdrop-blur-xl flex items-center justify-between px-6 sticky top-0 z-30 no-print">
        <div className="flex items-center gap-2">
          <div className="w-10 h-10 bg-stone-900 rounded-xl flex items-center justify-center text-white shadow-lg">
            <PresentationIcon size={24} />
          </div>
          <h1 className="font-bold text-xl tracking-tighter text-stone-900">SCISLIDE<span className="text-emerald-600">AI</span> <span className="text-[10px] bg-red-600 text-white px-1.5 py-0.5 rounded ml-2 uppercase tracking-widest">Cinematic Mode</span></h1>
        </div>
        
        <div className="flex items-center gap-3">
          {saveStatus !== 'idle' && (
            <div className="flex items-center gap-2 text-[10px] font-bold uppercase tracking-widest text-emerald-600 animate-pulse">
              <Save size={12} />
              <span>{saveStatus === 'saving' ? 'Guardando...' : 'Guardado'}</span>
            </div>
          )}
          {slides.length > 0 && (
            <>
              <button
                onClick={handleNewPresentation}
                className="flex items-center gap-2 px-4 py-2 bg-stone-100 text-stone-600 rounded-full text-sm font-medium hover:bg-stone-200 transition-colors"
                title="Nueva Presentación"
              >
                <Plus size={16} />
                <span className="hidden sm:inline">Nueva</span>
              </button>
              <button
                onClick={() => setIsPresenting(true)}
                className="flex items-center gap-2 px-4 py-2 bg-emerald-600 text-white rounded-full text-sm font-medium hover:bg-emerald-700 transition-colors shadow-sm"
              >
                <Play size={16} fill="currentColor" />
                Presentar
              </button>
            </>
          )}
        </div>
      </header>

      <main className="max-w-7xl mx-auto p-6 grid grid-cols-1 lg:grid-cols-12 gap-8 no-print">
        {/* Left Column: Input & Navigation */}
        <div className="lg:col-span-4 space-y-6">
          <section className="bg-white rounded-2xl border border-stone-200 p-5 shadow-sm">
            <div className="flex items-center justify-between mb-4">
              <div className="flex items-center gap-2 text-stone-500">
                <FileText size={18} />
                <h2 className="text-sm font-semibold uppercase tracking-wider">Temario del Curso</h2>
              </div>
              <button 
                onClick={() => setSyllabus(`Mecanismos Moleculares de la Hipertrofia Muscular y Adaptaciones Neuromusculares en el Entrenamiento de Fuerza de Alta Intensidad: Una Revisión de la Evidencia Actual (2020-2025).
    
1. Introducción a la Mecanotransducción: El papel de la vía mTORC1 y la señalización de Akt.
2. Respuesta Hormonal Aguda vs. Crónica: Análisis de la Testosterona, GH e IGF-1 en el anabolismo.
3. Células Satélite y Mionúcleos: Dinámica de la regeneración y crecimiento tisular.
4. Adaptaciones Neurales: Reclutamiento de unidades motoras y frecuencia de disparo.
5. Aplicaciones Clínicas en Sarcopenia y Rehabilitación Post-Quirúrgica.`)}
                className="text-[10px] font-bold text-emerald-600 hover:text-emerald-700 uppercase tracking-widest border border-emerald-200 px-2 py-1 rounded-md hover:bg-emerald-50 transition-all"
              >
                Cargar Ejemplo
              </button>
            </div>
            <textarea
              value={syllabus}
              onChange={(e) => setSyllabus(e.target.value)}
              placeholder="Pega aquí el temario o los puntos clave de tu presentación..."
              className="w-full h-64 p-4 bg-stone-50 border border-stone-200 rounded-xl resize-none focus:ring-2 focus:ring-emerald-500 focus:border-transparent outline-none transition-all text-sm leading-relaxed"
            />
            <button
              onClick={handleGenerate}
              disabled={isLoading || !syllabus.trim()}
              className="w-full mt-4 flex flex-col items-center justify-center gap-1 py-3 bg-stone-900 text-white rounded-xl font-medium hover:bg-stone-800 disabled:opacity-50 disabled:cursor-not-allowed transition-all"
            >
              <div className="flex items-center gap-2">
                {isLoading ? (
                  <Loader2 className="animate-spin" size={18} />
                ) : (
                  <Sparkles size={18} />
                )}
                <span>{isLoading ? "Analizando Temario..." : "Generar Diapositivas"}</span>
              </div>
              {isLoading && <span className="text-[10px] opacity-60 font-normal">Esto puede tardar unos segundos</span>}
            </button>
          </section>

          {slides.length > 0 && (
            <section className="bg-white rounded-2xl border border-stone-200 p-5 shadow-sm">
              <div className="flex items-center gap-2 mb-4 text-stone-500">
                <Save size={18} />
                <h2 className="text-sm font-semibold uppercase tracking-wider">Archivo</h2>
              </div>
              <div className="grid grid-cols-2 gap-3">
                <button
                  onClick={handleSaveProject}
                  className="flex items-center justify-center gap-2 py-2 px-3 bg-stone-100 text-stone-700 rounded-lg text-xs font-medium hover:bg-stone-200 transition-all"
                  title="Guardar como archivo JSON para importar después"
                >
                  <Download size={14} />
                  JSON
                </button>
                <button
                  onClick={() => fileInputRef.current?.click()}
                  className="flex items-center justify-center gap-2 py-2 px-3 bg-stone-100 text-stone-700 rounded-lg text-xs font-medium hover:bg-stone-200 transition-all"
                >
                  <Upload size={14} />
                  Cargar
                </button>
                <button
                  onClick={handleExportPPTX}
                  className="col-span-2 flex items-center justify-center gap-2 py-3 px-3 bg-emerald-600 text-white rounded-xl text-sm font-black hover:bg-emerald-700 transition-all shadow-lg shadow-emerald-600/20 uppercase tracking-widest"
                >
                  <FileBarChart size={18} />
                  Exportar PowerPoint
                </button>
                <div className="col-span-2 grid grid-cols-2 gap-2 mt-2">
                  <button
                    onClick={() => handleExportImage('standard')}
                    className="flex items-center justify-center gap-2 py-2 px-2 bg-stone-900 text-white rounded-lg text-[10px] font-bold hover:bg-stone-800 transition-all uppercase tracking-tighter"
                  >
                    <FileImage size={14} />
                    PNG 300 DPI
                  </button>
                  <button
                    onClick={() => handleExportImage('high')}
                    className="flex items-center justify-center gap-2 py-2 px-2 bg-stone-900 text-white rounded-lg text-[10px] font-bold hover:bg-stone-800 transition-all uppercase tracking-tighter"
                  >
                    <FileImage size={14} />
                    PNG 600 DPI
                  </button>
                </div>
                <button
                  onClick={() => window.print()}
                  className="col-span-2 flex items-center justify-center gap-2 py-2 px-3 bg-stone-100 text-stone-500 rounded-lg text-[10px] font-bold hover:bg-stone-200 transition-all uppercase tracking-widest mt-2"
                >
                  <Printer size={14} />
                  Imprimir Todo (PDF del Navegador)
                </button>
                <input 
                  type="file" 
                  ref={fileInputRef} 
                  onChange={handleLoadProject} 
                  accept=".json" 
                  className="hidden" 
                />
              </div>
            </section>
          )}

          {slides.length > 0 && (
            <section className="bg-white rounded-2xl border border-stone-200 p-5 shadow-sm">
              <div className="flex items-center gap-2 mb-4 text-stone-500">
                <Save size={18} />
                <h2 className="text-sm font-semibold uppercase tracking-wider">Archivo</h2>
              </div>
              <div className="grid grid-cols-2 gap-3">
                <button
                  onClick={handleSaveProject}
                  className="flex items-center justify-center gap-2 py-2 px-3 bg-stone-100 text-stone-700 rounded-lg text-xs font-medium hover:bg-stone-200 transition-all"
                  title="Guardar como archivo JSON para importar después"
                >
                  <Download size={14} />
                  JSON
                </button>
                <button
                  onClick={() => fileInputRef.current?.click()}
                  className="flex items-center justify-center gap-2 py-2 px-3 bg-stone-100 text-stone-700 rounded-lg text-xs font-medium hover:bg-stone-200 transition-all"
                >
                  <Upload size={14} />
                  Cargar
                </button>
                <button
                  onClick={handleExportPPTX}
                  className="col-span-2 flex items-center justify-center gap-2 py-3 px-3 bg-emerald-600 text-white rounded-xl text-sm font-black hover:bg-emerald-700 transition-all shadow-lg shadow-emerald-600/20 uppercase tracking-widest"
                >
                  <PresentationIcon size={18} />
                  Exportar PowerPoint
                </button>
                <div className="col-span-2 grid grid-cols-2 gap-2 mt-2">
                  <button
                    onClick={() => handleExportImage('standard')}
                    className="flex items-center justify-center gap-2 py-2 px-2 bg-stone-900 text-white rounded-lg text-[10px] font-bold hover:bg-stone-800 transition-all uppercase tracking-tighter"
                  >
                    <FileImage size={14} />
                    PNG 300 DPI
                  </button>
                  <button
                    onClick={() => handleExportImage('high')}
                    className="flex items-center justify-center gap-2 py-2 px-2 bg-stone-900 text-white rounded-lg text-[10px] font-bold hover:bg-stone-800 transition-all uppercase tracking-tighter"
                  >
                    <FileImage size={14} />
                    PNG 600 DPI
                  </button>
                </div>
                <button
                  onClick={() => window.print()}
                  className="col-span-2 flex items-center justify-center gap-2 py-2 px-3 bg-stone-100 text-stone-500 rounded-lg text-[10px] font-bold hover:bg-stone-200 transition-all uppercase tracking-widest mt-2"
                >
                  <Printer size={14} />
                  Imprimir Todo (PDF)
                </button>
                <input 
                  type="file" 
                  ref={fileInputRef} 
                  onChange={handleLoadProject} 
                  accept=".json" 
                  className="hidden" 
                />
              </div>
            </section>
          )}

          {slides.length > 0 && (
            <section className="bg-white rounded-2xl border border-stone-200 p-5 shadow-sm overflow-hidden">
              <div className="flex items-center gap-2 mb-4 text-stone-500">
                <Search size={18} />
                <h2 className="text-sm font-semibold uppercase tracking-wider">Navegación ({slides.length + 1})</h2>
              </div>
              <div className="space-y-2 max-h-[400px] overflow-y-auto pr-2 custom-scrollbar">
                {slides.map((slide, idx) => (
                  <button
                    key={slide.id}
                    onClick={() => setCurrentSlideIndex(idx)}
                    className={cn(
                      "w-full text-left p-3 rounded-lg text-sm transition-all border",
                      currentSlideIndex === idx 
                        ? "bg-emerald-50 border-emerald-200 text-emerald-900 font-medium" 
                        : "bg-transparent border-transparent text-stone-600 hover:bg-stone-50"
                    )}
                  >
                    <span className="opacity-50 mr-2">{idx + 1}.</span>
                    {slide.title}
                  </button>
                ))}
                <button
                  onClick={() => setCurrentSlideIndex(slides.length)}
                  className={cn(
                    "w-full text-left p-3 rounded-lg text-sm transition-all border",
                    currentSlideIndex === slides.length 
                      ? "bg-emerald-50 border-emerald-200 text-emerald-900 font-medium" 
                      : "bg-transparent border-transparent text-stone-600 hover:bg-stone-50"
                  )}
                >
                  <span className="opacity-50 mr-2">{slides.length + 1}.</span>
                  Referencias Bibliográficas
                </button>
              </div>
            </section>
          )}
        </div>

        {/* Right Column: Preview */}
        <div className="lg:col-span-8 space-y-6">
          {slides.length > 0 ? (
            <div className="space-y-4">
              <div className="aspect-video bg-white rounded-3xl border border-stone-200 shadow-xl overflow-hidden relative group">
                    <div
                      ref={slideRef}
                      className="w-full h-full flex flex-col p-8 bg-[#0A0A0A]"
                    >
                    {currentSlideIndex < slides.length ? (
                      <div className="flex-1 flex flex-col">
                        <div className="mb-6 text-center">
                          <h3 className="text-3xl md:text-4xl font-black tracking-tighter text-white leading-tight uppercase">
                            {slides[currentSlideIndex]?.title?.split(':').map((part: string, i: number) => (
                              <span key={i} className={i > 0 ? "text-[#FF0000]" : ""}>
                                {i > 0 ? ` : ${part}` : part}
                              </span>
                            ))}
                          </h3>
                          {slides[currentSlideIndex]?.subtitle && (
                            <p className="text-stone-400 text-lg font-bold mt-2 uppercase tracking-widest">{slides[currentSlideIndex]?.subtitle}</p>
                          )}
                        </div>

                        <div className="flex-1 grid grid-cols-1 md:grid-cols-[1fr_1.2fr] gap-8 items-center">
                          <div className="relative aspect-video rounded-2xl bg-stone-900 overflow-hidden border border-white/10 shadow-2xl group">
                            {slides[currentSlideIndex]?.imageUrl ? (
                              <>
                                <img 
                                  src={slides[currentSlideIndex].imageUrl} 
                                  alt={slides[currentSlideIndex].title}
                                  className="w-full h-full object-cover"
                                  referrerPolicy="no-referrer"
                                />
                                <div className="absolute inset-0 bg-black/40 opacity-0 group-hover:opacity-100 transition-opacity flex items-center justify-center">
                                  <button
                                    onClick={() => slides[currentSlideIndex] && handleGenerateImage(slides[currentSlideIndex].id)}
                                    disabled={generatingImages[slides[currentSlideIndex]?.id || '']}
                                    className="p-3 bg-white/20 hover:bg-white/30 text-white rounded-full backdrop-blur-md transition-all transform hover:scale-110 disabled:opacity-50"
                                    title="Regenerar Imagen"
                                  >
                                    {generatingImages[slides[currentSlideIndex]?.id || ''] ? (
                                      <Loader2 className="animate-spin" size={20} />
                                    ) : (
                                      <RefreshCw size={20} />
                                    )}
                                  </button>
                                </div>
                              </>
                            ) : (
                              <div className="w-full h-full flex flex-col items-center justify-center gap-2 p-4 text-center">
                                <ImageIcon size={32} className="text-stone-700" />
                                <button
                                  onClick={() => slides[currentSlideIndex] && handleGenerateImage(slides[currentSlideIndex].id)}
                                  disabled={generatingImages[slides[currentSlideIndex]?.id || '']}
                                  className="px-3 py-1.5 bg-stone-800 text-white rounded-lg text-[10px] font-medium hover:bg-stone-700 transition-all flex items-center gap-2"
                                >
                                  {generatingImages[slides[currentSlideIndex]?.id || ''] ? (
                                    <Loader2 className="animate-spin" size={12} />
                                  ) : (
                                    <Sparkles size={12} />
                                  )}
                                  Generar IA
                                </button>
                              </div>
                            )}
                          </div>

                          <div className="space-y-4">
                            <div className="prose prose-invert prose-stone prose-xl max-w-none text-stone-200 leading-relaxed font-medium">
                              <Markdown
                                components={{
                                  strong: ({node, ...props}) => <span className="text-[#FF0000] font-black" {...props} />,
                                  li: ({node, ...props}) => <li className="mb-3 marker:text-[#FF0000]" {...props} />,
                                  p: ({node, ...props}) => <p className="mb-4" {...props} />
                                }}
                              >
                                {slides[currentSlideIndex]?.content || ''}
                              </Markdown>
                            </div>
                          </div>
                        </div>
                      </div>
                    ) : (
                      <div className="w-full h-full flex flex-col bg-[#0A0A0A]">
                        <div className="flex items-center gap-3 mb-8">
                          <BookOpen className="text-[#FF0000]" size={32} />
                          <h3 className="text-4xl font-black tracking-tight text-white uppercase">
                            Referencias Bibliográficas
                          </h3>
                        </div>
                        <div className="flex-1 overflow-y-auto pr-4 custom-scrollbar">
                          <ul className="space-y-4">
                            {allReferences.map((ref, i) => (
                              <li key={i} className="flex gap-4 p-4 bg-stone-900 rounded-xl border border-white/5 text-sm text-stone-300 leading-relaxed">
                                <span className="font-mono text-[#FF0000] font-bold">[{i + 1}]</span>
                                {ref}
                              </li>
                            ))}
                            {allReferences.length === 0 && (
                              <p className="text-stone-500 italic">No se encontraron referencias específicas.</p>
                            )}
                          </ul>
                        </div>
                      </div>
                    )}
                  </div>

                {/* Navigation Overlay */}
                <div className="absolute bottom-6 right-6 flex gap-2 opacity-0 group-hover:opacity-100 transition-opacity">
                  <button
                    onClick={prevSlide}
                    disabled={currentSlideIndex === 0}
                    className="p-2 bg-white/90 backdrop-blur shadow-lg border border-stone-200 rounded-full hover:bg-white disabled:opacity-50 transition-all"
                  >
                    <ChevronLeft size={20} />
                  </button>
                  <button
                    onClick={nextSlide}
                    disabled={currentSlideIndex === slides.length}
                    className="p-2 bg-white/90 backdrop-blur shadow-lg border border-stone-200 rounded-full hover:bg-white disabled:opacity-50 transition-all"
                  >
                    <ChevronRight size={20} />
                  </button>
                </div>
              </div>

              {/* Slide Info */}
              {currentSlideIndex < slides.length && (
                <div className="bg-white rounded-2xl border border-stone-200 p-6 shadow-sm space-y-6">
                  <div className="flex items-center justify-between">
                    <h4 className="text-sm font-black text-stone-900 uppercase tracking-wider">Notas Magistrales del Docente</h4>
                    <span className="text-xs text-stone-400 font-mono">ID: {slides[currentSlideIndex]?.id || 'N/A'}</span>
                  </div>
                  <div className="bg-stone-50 p-6 rounded-2xl border border-stone-100 italic text-stone-700 leading-relaxed text-sm prose prose-stone max-w-none">
                    <Markdown>{slides[currentSlideIndex]?.teacherNotes || 'Sin notas.'}</Markdown>
                    
                    <div className="mt-6 pt-6 border-t border-stone-200 space-y-4 not-italic">
                      <div>
                        <h5 className="text-[10px] font-black uppercase tracking-widest text-emerald-600 mb-2">Base Fisiológica (Referencia)</h5>
                        <p className="text-xs text-stone-600 leading-relaxed">{slides[currentSlideIndex]?.physiologicalBasis}</p>
                      </div>
                      <div>
                        <h5 className="text-[10px] font-black uppercase tracking-widest text-emerald-600 mb-2">Fuentes y DOIs</h5>
                        <div className="flex flex-wrap gap-2">
                          {slides[currentSlideIndex]?.doiList?.map((doi, i) => (
                            <a 
                              key={i} 
                              href={doi.url} 
                              target="_blank" 
                              rel="noopener noreferrer"
                              className="text-[10px] text-emerald-700 hover:underline font-mono"
                            >
                              [{i+1}] {doi.doi}
                            </a>
                          ))}
                        </div>
                      </div>
                    </div>
                  </div>
                  
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                    <div className="space-y-2">
                      <p className="text-xs font-black text-stone-500 uppercase tracking-widest">Prompt Biomédico:</p>
                      <p className="text-[10px] text-stone-400 bg-stone-50 p-3 rounded-lg border border-stone-100 font-mono">
                        {slides[currentSlideIndex]?.imagePrompt || 'N/A'}
                      </p>
                    </div>
                    <div className="space-y-2">
                      <p className="text-xs font-black text-stone-500 uppercase tracking-widest">Limitaciones Metodológicas:</p>
                      <ul className="text-xs text-stone-600 space-y-2">
                        {(slides[currentSlideIndex]?.evidenceTable || []).map((e, i) => (
                          <li key={i} className="flex gap-2">
                            <span className="text-[#FF0000] font-bold">!</span> {e.limitations}
                          </li>
                        ))}
                      </ul>
                    </div>
                  </div>
                </div>
              )}
            </div>
          ) : (
            <div className="h-full min-h-[500px] flex flex-col items-center justify-center text-center p-12 bg-white rounded-3xl border-2 border-dashed border-stone-200">
              <div className="w-20 h-20 bg-stone-50 rounded-full flex items-center justify-center mb-6">
                <PresentationIcon size={40} className="text-stone-300" />
              </div>
              <h3 className="text-xl font-semibold text-stone-900 mb-2">Comienza tu Presentación</h3>
              <p className="text-stone-500 max-w-md mx-auto leading-relaxed">
                Ingresa el temario de tu curso o ponencia en el panel de la izquierda y deja que la IA diseñe una experiencia profesional basada en ciencia.
              </p>
            </div>
          )}
        </div>
      </main>

      {/* Presentation Mode Overlay */}
        {isPresenting && (
          <div
            className="fixed inset-0 z-[100] bg-black flex items-center justify-center no-print"
          >
            <button
              onClick={() => setIsPresenting(false)}
              className="absolute top-8 right-8 text-white bg-red-600 hover:bg-red-700 transition-all z-[110] flex items-center gap-3 px-8 py-4 rounded-full shadow-[0_0_30px_rgba(220,38,38,0.5)] font-black uppercase tracking-[0.2em] scale-100 hover:scale-105 active:scale-95 border-2 border-red-500/50"
            >
              <X size={28} />
              <span>Finalizar Ponencia</span>
            </button>

            <div className="w-full h-full flex flex-col bg-[#050505] overflow-hidden">
                <div
                  className="w-full h-full flex flex-col p-24"
                >
                  {currentSlideIndex < slides.length ? (
                    <>
                      <div className="flex-1 flex flex-col">
                        {/* Header Section */}
                        <div className="mb-12 text-center">
                          <h3 className={cn(
                            "font-black tracking-tighter text-white leading-[0.85] uppercase mb-4 transition-all duration-500",
                            (slides[currentSlideIndex]?.title?.length || 0) > 40 ? "text-5xl lg:text-7xl" : "text-7xl lg:text-9xl"
                          )}>
                            {slides[currentSlideIndex]?.title?.split(':').map((part: string, i: number) => (
                              <span key={i} className={i > 0 ? "text-[#FF0000]" : ""}>
                                {i > 0 ? ` : ${part}` : part}
                              </span>
                            ))}
                          </h3>
                          {slides[currentSlideIndex]?.subtitle && (
                            <p className="text-stone-400 text-3xl lg:text-5xl font-black mt-4 uppercase tracking-[0.2em]">{slides[currentSlideIndex]?.subtitle}</p>
                          )}
                        </div>

                        {/* Content Section */}
                        <div className={cn(
                          "flex-1 grid grid-cols-1 lg:grid-cols-[1fr_1.5fr] gap-12 lg:gap-32 items-center",
                          currentSlideIndex % 2 === 0 ? "" : "lg:flex-row-reverse"
                        )}>
                          {/* Image Container with Gradient Blend */}
                          <div className={cn(
                            "relative aspect-video lg:aspect-square w-full h-full overflow-hidden group",
                            currentSlideIndex % 2 === 0 ? "order-2" : "order-1"
                          )}>
                            {slides[currentSlideIndex]?.imageUrl ? (
                              <div className="relative w-full h-full">
                                <img 
                                  src={slides[currentSlideIndex].imageUrl} 
                                  alt={slides[currentSlideIndex].title}
                                  className="w-full h-full object-cover transition-transform duration-[2000ms] group-hover:scale-110"
                                  referrerPolicy="no-referrer"
                                />
                                {/* Gradient Masks to blend into black background */}
                                <div className={cn(
                                  "absolute inset-0 pointer-events-none",
                                  "bg-gradient-to-t from-[#050505] via-transparent to-transparent",
                                  currentSlideIndex % 2 === 0 
                                    ? "bg-gradient-to-l from-[#050505] via-transparent to-transparent" 
                                    : "bg-gradient-to-r from-[#050505] via-transparent to-transparent"
                                )} />
                                
                                <div className="absolute inset-0 bg-black/20 opacity-0 group-hover:opacity-100 transition-opacity flex items-center justify-center">
                                  <button
                                    onClick={() => slides[currentSlideIndex] && handleGenerateImage(slides[currentSlideIndex].id)}
                                    disabled={generatingImages[slides[currentSlideIndex]?.id || '']}
                                    className="p-6 bg-white/10 hover:bg-white/20 text-white rounded-full backdrop-blur-xl border border-white/20 transition-all transform hover:scale-110 disabled:opacity-50 flex items-center gap-4"
                                  >
                                    {generatingImages[slides[currentSlideIndex]?.id || ''] ? (
                                      <Loader2 className="animate-spin" size={32} />
                                    ) : (
                                      <RefreshCw size={32} />
                                    )}
                                    <span className="text-lg font-black uppercase tracking-widest">Regenerar</span>
                                  </button>
                                </div>
                              </div>
                            ) : (
                              <div className="w-full h-full flex flex-col items-center justify-center gap-10 text-stone-800 bg-stone-900/50 rounded-[40px] border border-white/5">
                                <ImageIcon size={120} strokeWidth={0.5} />
                                <p className="text-2xl font-black uppercase tracking-[0.6em] opacity-20">Visual Core</p>
                              </div>
                            )}
                          </div>

                          <div className={cn(
                            "space-y-10",
                            currentSlideIndex % 2 === 0 ? "order-1" : "order-2"
                          )}>
                            <div className={cn(
                              "prose prose-invert max-w-none text-stone-200 leading-[1.1] font-bold transition-all duration-500",
                              (slides[currentSlideIndex]?.content?.length || 0) > 200 ? "prose-xl lg:prose-2xl" : "prose-2xl lg:prose-[3.5rem]"
                            )}>
                              <Markdown 
                                components={{
                                  strong: ({node, ...props}) => <span className="text-[#FF0000] font-black" {...props} />,
                                  li: ({node, ...props}) => <li className="mb-6 marker:text-[#FF0000]" {...props} />,
                                  p: ({node, ...props}) => <p className="mb-6" {...props} />
                                }}
                              >
                                {slides[currentSlideIndex]?.content || ''}
                              </Markdown>
                            </div>
                          </div>
                        </div>
                      </div>
                    </>
                  ) : (
                    <div className="w-full h-full flex flex-col bg-[#050505]">
                      <div className="flex items-center gap-6 mb-12">
                        <BookOpen className="text-[#FF0000]" size={64} />
                        <h3 className="text-6xl lg:text-8xl font-black tracking-tighter text-white uppercase">
                          Referencias Bibliográficas
                        </h3>
                      </div>
                      <div className="flex-1 overflow-y-auto pr-8 custom-scrollbar">
                        <ul className="grid grid-cols-1 md:grid-cols-2 gap-6">
                          {allReferences.map((ref, i) => (
                            <li key={i} className="flex gap-6 p-8 bg-stone-900 rounded-3xl border border-white/5 text-lg text-stone-300 leading-relaxed">
                              <span className="font-mono text-[#FF0000] font-bold text-2xl">[{i + 1}]</span>
                              {ref}
                            </li>
                          ))}
                        </ul>
                      </div>
                    </div>
                  )}
                </div>

              {/* Presentation Controls */}
              <div className="absolute bottom-12 left-1/2 -translate-x-1/2 flex gap-6 z-[120]">
                <button
                  onClick={prevSlide}
                  disabled={currentSlideIndex === 0}
                  className="w-16 h-16 flex items-center justify-center bg-white/5 hover:bg-white/10 text-white rounded-full disabled:opacity-10 transition-all backdrop-blur-md border border-white/10"
                >
                  <ChevronLeft size={36} />
                </button>
                <button
                  onClick={nextSlide}
                  disabled={currentSlideIndex === slides.length}
                  className="w-16 h-16 flex items-center justify-center bg-emerald-600 text-white hover:bg-emerald-500 rounded-full disabled:opacity-20 transition-all shadow-[0_0_30px_rgba(16,185,129,0.4)]"
                >
                  <ChevronRight size={36} />
                </button>
              </div>
            </div>
          </div>
        )}

      {/* Print View (Hidden normally) */}
      <div className="hidden print:block print-container">
        {slides.map((slide, index) => (
          <div key={slide.id} className="w-[1920px] h-[1080px] bg-white p-20 flex flex-col page-break-after-always">
            <div className="flex-1 grid grid-cols-2 gap-20 items-center">
              <div className="space-y-12">
                <h3 className="text-5xl font-bold tracking-tight text-stone-900 leading-[1.1]">
                  {slide.title}
                </h3>
                <div className="prose prose-xl prose-stone max-w-none text-stone-700 leading-relaxed font-medium">
                  <Markdown>{slide.content}</Markdown>
                </div>
              </div>
              <div className="relative aspect-square rounded-3xl bg-stone-100 overflow-hidden border border-stone-200">
                {slide.imageUrl && (
                  <img 
                    src={slide.imageUrl} 
                    alt={slide.title}
                    className="w-full h-full object-cover"
                    referrerPolicy="no-referrer"
                  />
                )}
              </div>
            </div>
          </div>
        ))}
        {/* References Slide for Print */}
        <div className="w-[1920px] h-[1080px] bg-white p-20 flex flex-col">
          <div className="flex items-center gap-6 mb-12">
            <BookOpen className="text-emerald-600" size={64} />
            <h3 className="text-7xl font-bold tracking-tight text-stone-900">
              Referencias Bibliográficas
            </h3>
          </div>
          <div className="flex-1">
            <ul className="grid grid-cols-2 gap-6">
              {allReferences.map((ref, i) => (
                <li key={i} className="flex gap-6 p-8 bg-stone-50 rounded-3xl border border-stone-100 text-lg text-stone-600 leading-relaxed">
                  <span className="font-mono text-emerald-600 font-bold text-2xl">[{i + 1}]</span>
                  {ref}
                </li>
              ))}
            </ul>
          </div>
        </div>
      </div>

      <style>{`
        .custom-scrollbar::-webkit-scrollbar {
          width: 6px;
        }
        .custom-scrollbar::-webkit-scrollbar-track {
          background: transparent;
        }
        .custom-scrollbar::-webkit-scrollbar-thumb {
          background: #E7E5E4;
          border-radius: 10px;
        }
        .custom-scrollbar::-webkit-scrollbar-thumb:hover {
          background: #D6D3D1;
        }

        @media print {
          @page {
            size: 1920px 1080px;
            margin: 0;
          }
          body * {
            visibility: hidden;
          }
          .print-container, .print-container * {
            visibility: visible;
          }
          .print-container {
            position: absolute;
            left: 0;
            top: 0;
            width: 100%;
          }
          .no-print {
            display: none !important;
          }
          .page-break-after-always {
            page-break-after: always;
          }
        }
      `}</style>
    </div>
  );
}
