import { useState, useEffect } from "react";
import { Flashcard, TargetStack } from "../types";
import { HelpCircle, RefreshCw, Check, ArrowRight, BookOpen, AlertCircle, ChevronLeft } from "lucide-react";

const INITIAL_CARDS: Record<string, Omit<Flashcard, "id">[]> = {
  ".NET / C#": [
    {
      category: ".NET / C#",
      front: "What is the difference between Managed and Unmanaged code?",
      back: "• Managed Code is executed by the CLR (Common Language Runtime) inside a secure virtual sandbox. It handles safety, garbage collection, and type verification.\n• Unmanaged Code runs directly on the raw OS without runtime mediation (e.g. C++ references dls). It lacks automatic memory reclaiming."
    },
    {
      category: ".NET / C#",
      front: "Explain C# 'deferred execution' (lazy loading) in LINQ.",
      back: "• Query definitions do not execute immediately when declared.\n• The database query triggers ONLY when we access or loop over the results (e.g., using 'foreach', or immediate execution methods like '.ToList()', '.First()', '.Count()').\n• This allows combining filters dynamically without hitting the database repeatedly."
    },
    {
      category: ".NET / C#",
      front: "What is the Garbage Collector (GC) Generation mechanism?",
      back: "• Gen 0: Short-lived objects (e.g. local loop variables). Collected frequently.\n• Gen 1: Buffer generation for objects transitioning between short and long life.\n• Gen 2: Long-lived objects (e.g. static configuration classes). Collected rarely because traversing them is expensive."
    }
  ],
  "React": [
    {
      category: "React",
      front: "How does the virtual DOM improve UI loading speeds?",
      back: "• React keeps a lightweight javascript copy of the real DOM.\n• On state updates, a new representation is calculated and matched ('diffed') against the previous virtual layout.\n• Instantly batch-updates ONLY the exact DOM elements that changed, reducing heavy browser painting delays."
    },
    {
      category: "React",
      front: "What are the rules of React Hooks?",
      back: "• Rule 1: Only call Hooks at the top level. Do not invoke them inside cycles, nested conditional if blocks, or helper functions.\n• Rule 2: Only call Hooks from React Function Components or Custom Hooks, never from vanilla JavaScript helpers."
    }
  ],
  "SharePoint Online": [
    {
      category: "SharePoint Online",
      front: "What is SharePoint API Throttling (HTTP 429)?",
      back: "• SharePoint Online throttles user requests to maintain shared cloud stability.\n• When a tenant or account exceeds volume thresholds, Microsoft returns a '429 Too Many Requests' code containing a 'Retry-After' duration.\n• Real-world fix: Use exponential backoff retries with PnP core client packages."
    },
    {
      category: "SharePoint Online",
      front: "What is CSOM (Client-Side Object Model)?",
      back: "• A secure programmatic API library (available in C# or Silverlight days, now modern TS) letting external desktop apps or scripts execute structured batch queries inside SharePoint Online without manual REST call parsing."
    }
  ],
  "SPFx": [
    {
      category: "SPFx",
      front: "What is the function of SPFx Tenant-Wide Deployment?",
      back: "• Allows a SharePoint administrator to deploy a single app package (.sppkg) into the centralized App Catalog.\n• Exposes the WebPart instantly across every site collection in the enterprise without requiring individual manual activation on every separate site collection."
    },
    {
      category: "SPFx",
      front: "What is the standard tool suite for developing SPFx solutions?",
      back: "• Yeoman (@microsoft/generator-sharepoint) is used to scaffold code and project layouts.\n• Gulp runs localized compilation and pack actions (e.g. 'gulp bundle --ship' and 'gulp package-solution --ship')."
    }
  ]
};

export default function FlashcardsView({ targetStack }: { targetStack: TargetStack }) {
  const categories = targetStack.coreTech;
  const [selectedCategory, setSelectedCategory] = useState<string>(categories[0] || "React");
  const [cards, setCards] = useState<Flashcard[]>([]);
  const [currentIndex, setCurrentIndex] = useState(0);
  const [isFlipped, setIsFlipped] = useState(false);
  const [masteredIds, setMasteredIds] = useState<Set<string>>(new Set());
  const [isGenerating, setIsGenerating] = useState(false);
  const [errorStatus, setErrorStatus] = useState<string | null>(null);

  // Sync selectedCategory when the technology stack changes
  useEffect(() => {
    if (categories.length > 0) {
      setSelectedCategory(categories[0]);
    }
  }, [targetStack]);

  // Initialize with initial hardcoded cards or rich dynamically formatted fallback cards
  useEffect(() => {
    const fallbackCards = INITIAL_CARDS[selectedCategory] || [
      {
        category: selectedCategory,
        front: `What is the primary mechanism or language design pattern for asynchronous non-blocking processes in ${selectedCategory}?`,
        back: `• It relies on native async-await keywords, Promise engines, or routine drivers depending on ${selectedCategory}.\n• This avoids thread or process blocking behavior during slower background database reads and third-party Web API fetches.`
      },
      {
        category: selectedCategory,
        front: `How are API config secrets or tokens securely stored in a ${selectedCategory} production environment?`,
        back: `• Never commit credential values, database connections, or secret tokens inside the public client client code.\n• Inject them as private environment variables or load them dynamically via cloud key vaults at server launch.`
      },
      {
        category: selectedCategory,
        front: `How do you systematically clean up and release unmanaged resources inside ${selectedCategory}?`,
        back: `• Wrap heavy connections (Sockets, HTTP connections, database readers) in standard try-finally, with-statements, or IDisposable using contexts.\n• Unsubscribe from any active loops to prevent memory leakages.`
      }
    ];

    const defaultData = fallbackCards.map((c, i) => ({
      ...c,
      id: `${selectedCategory}-${i}`
    }));
    setCards(defaultData);
    setCurrentIndex(0);
    setIsFlipped(false);
  }, [selectedCategory, targetStack]);

  const handleNext = () => {
    setIsFlipped(false);
    setTimeout(() => {
      setCurrentIndex((prev) => (prev + 1) % cards.length);
    }, 150);
  };

  const handlePrev = () => {
    setIsFlipped(false);
    setTimeout(() => {
      setCurrentIndex((prev) => (prev - 1 + cards.length) % cards.length);
    }, 150);
  };

  const handleFlip = () => {
    setIsFlipped(!isFlipped);
  };

  const markCurrentAsMastered = () => {
    const currentCard = cards[currentIndex];
    if (currentCard) {
      setMasteredIds((prev) => {
        const next = new Set(prev);
        if (next.has(currentCard.id)) {
          next.delete(currentCard.id);
        } else {
          next.add(currentCard.id);
        }
        return next;
      });
    }
  };

  const generateAdditionalCards = async () => {
    setIsGenerating(true);
    setErrorStatus(null);
    try {
      const response = await fetch("/api/flashcards/generate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ 
          category: selectedCategory,
          role: targetStack.role,
          level: targetStack.level,
          technologies: targetStack.coreTech
        }),
      });

      if (!response.ok) {
        const errJson = await response.json();
        throw new Error(errJson.error || "Failed to contact Gemini API.");
      }

      const data = await response.json();
      if (data.flashcards && data.flashcards.length > 0) {
        const parsed: Flashcard[] = data.flashcards.map((fc: any, i: number) => ({
          id: `gemini-${selectedCategory}-${Date.now()}-${i}`,
          category: selectedCategory,
          front: fc.front,
          back: fc.back
        }));
        setCards(parsed);
        setCurrentIndex(0);
        setIsFlipped(false);
      } else {
        throw new Error("No flashcards returned from Gemini.");
      }
    } catch (err: any) {
      setErrorStatus(err.message || "Failed to generate card deck.");
    } finally {
      setIsGenerating(false);
    }
  };

  const currentCard = cards[currentIndex];
  const isMastered = currentCard ? masteredIds.has(currentCard.id) : false;
  const masteredCount = cards.filter((card) => masteredIds.has(card.id)).length;
  const progressPercent = cards.length > 0 ? Math.round((masteredCount / cards.length) * 100) : 0;

  return (
    <div className="bg-white rounded-xl shadow-xs border border-slate-100 p-6 space-y-6" id="flashcards-main">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div>
          <h2 className="text-xl font-bold text-slate-900">Interactive Revision Flashcards</h2>
          <p className="text-sm text-slate-500">Quick core concepts testing inside major interview topics</p>
        </div>
        <button
          onClick={generateAdditionalCards}
          disabled={isGenerating}
          className="flex items-center gap-2 px-4 py-2 text-xs font-semibold text-indigo-600 bg-indigo-50 hover:bg-indigo-100 disabled:bg-slate-100 disabled:text-slate-400 rounded-lg transition-colors cursor-pointer"
          id="btn-generate-flashcards"
        >
          <RefreshCw className={`h-4 w-4 ${isGenerating ? "animate-spin" : ""}`} />
          {isGenerating ? "Generating Deck..." : "Generate Custom AI Cards"}
        </button>
      </div>

      {errorStatus && (
        <div className="p-3 bg-rose-50 border border-rose-100 text-rose-800 rounded-lg text-xs flex items-center gap-2">
          <AlertCircle className="h-4 w-4 shrink-0" />
          <span>{errorStatus}</span>
        </div>
      )}

      {/* Category selector */}
      <div className="flex flex-wrap gap-2">
        {categories.map((cat) => (
          <button
            key={cat}
            onClick={() => setSelectedCategory(cat)}
            className={`px-3 py-1.5 text-xs font-semibold rounded-lg transition-colors ${
              selectedCategory === cat
                ? "bg-slate-950 text-white"
                : "bg-slate-100 text-slate-600 hover:bg-slate-200"
            }`}
            id={`fc-cat-${cat.replace(/\s+/g, '-').replace('/', '')}`}
          >
            {cat}
          </button>
        ))}
      </div>

      {cards.length > 0 && currentCard ? (
        <div className="space-y-6">
          {/* Card element - Flip animation container */}
          <div className="h-64 perspective-1000 w-full" id="flashcard-container">
            <div
              onClick={handleFlip}
              className={`relative w-full h-full duration-500 transform-style-3d cursor-pointer select-none ${
                isFlipped ? "rotate-y-180" : ""
              }`}
              id="flashcard-inner"
            >
              {/* Front Side */}
              <div className="absolute inset-0 w-full h-full bg-slate-50 border border-slate-200 rounded-2xl p-6 flex flex-col justify-between backface-hidden shadow-xs">
                <div className="flex justify-between items-center text-xs text-slate-400 font-semibold font-mono">
                  <span>CONCEPT QUESTION</span>
                  <span>{selectedCategory}</span>
                </div>
                <div className="text-slate-800 font-bold text-lg md:text-xl text-center px-4">
                  {currentCard.front}
                </div>
                <div className="text-xs text-slate-400 text-center gap-1 flex items-center justify-center font-medium">
                  <HelpCircle className="h-3.5 w-3.5" /> Click anywhere to reveal answer
                </div>
              </div>

              {/* Back Side */}
              <div className="absolute inset-0 w-full h-full bg-indigo-950 border border-indigo-900 rounded-2xl p-6 flex flex-col justify-between backface-hidden rotate-y-180 text-white shadow-xs overflow-auto">
                <div className="flex justify-between items-center text-xs text-indigo-300 font-semibold font-mono">
                  <span>EXPLANATION</span>
                  <span>{selectedCategory}</span>
                </div>
                <div className="my-auto py-2 text-sm text-indigo-100 leading-relaxed whitespace-pre-line text-left">
                  {currentCard.back}
                </div>
                <div className="text-xs text-indigo-400 text-center flex items-center justify-center gap-1">
                  Click to turn back front
                </div>
              </div>
            </div>
          </div>

          {/* Controls */}
          <div className="flex items-center justify-between" id="flashcard-controls">
            <div className="flex gap-2">
              <button
                onClick={handlePrev}
                className="p-2 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-lg transition-colors cursor-pointer"
                aria-label="Previous Flashcard"
                id="btn-fc-prev"
              >
                <ChevronLeft className="h-5 w-5" />
              </button>
              <button
                onClick={handleNext}
                className="p-2 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-lg transition-colors cursor-pointer"
                aria-label="Next Flashcard"
                id="btn-fc-next"
              >
                <ArrowRight className="h-5 w-5" />
              </button>
            </div>

            <div className="flex items-center gap-3">
              <span className="text-xs font-semibold text-slate-500 font-mono">
                Card {currentIndex + 1} of {cards.length}
              </span>
              <button
                onClick={markCurrentAsMastered}
                className={`flex items-center gap-1 px-3 py-1.5 text-xs font-bold rounded-lg transition-colors cursor-pointer ${
                  isMastered
                    ? "bg-emerald-100 text-emerald-800"
                    : "bg-slate-100 text-slate-700 hover:bg-slate-200"
                }`}
                id="btn-fc-master"
              >
                <Check className={`h-3.5 w-3.5 ${isMastered ? "stroke-[3px]" : ""}`} />
                {isMastered ? "Mastered!" : "Mark Mastered"}
              </button>
            </div>
          </div>

          {/* Mastered Progress Bar */}
          <div className="space-y-2">
            <div className="flex justify-between items-center text-xs font-semibold text-slate-500">
              <span>Deck Study Progress:</span>
              <span className="font-mono text-slate-800">{masteredCount} of {cards.length} ({progressPercent}%)</span>
            </div>
            <div className="w-full bg-slate-100 rounded-full h-2 overflow-hidden">
              <div
                className="bg-emerald-500 h-2 rounded-full transition-all duration-350"
                style={{ width: `${progressPercent}%` }}
              ></div>
            </div>
          </div>
        </div>
      ) : (
        <div className="py-12 text-center text-slate-400 text-sm">
          No cards loaded. Select a different category or click "Generate Custom AI Cards".
        </div>
      )}
    </div>
  );
}
