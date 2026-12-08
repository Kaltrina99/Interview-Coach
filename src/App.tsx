import { useState, useEffect } from "react";
import InteractiveInterviewer from "./components/InteractiveInterviewer";
import CodingChallenges from "./components/CodingChallenges";
import TriviaQuiz from "./components/TriviaQuiz";
import FlashcardsView from "./components/FlashcardsView";
import CheatSheet from "./components/CheatSheet";
import { MessageSquare, Code2, GraduationCap, Copy, BookOpen, CheckCircle, BadgeInfo, Settings, Sparkles, User, Briefcase, RefreshCw } from "lucide-react";
import { TargetStack } from "./types";

const STACK_PRESETS = [
  {
    name: "SharePoint & .NET Specialist (Enterprise)",
    role: "SharePoint & .NET Developer",
    level: "Senior",
    coreTech: ["SharePoint Online", "SPFx", ".NET / C#", "React"]
  },
  {
    name: "React Full-Stack Engineer (Modern Web)",
    role: "Full-Stack Web Developer",
    level: "Senior",
    coreTech: ["React", "TypeScript", "Node.js", "PostgreSQL"]
  },
  {
    name: "AI & Cloud Integration Architect (Next-Gen)",
    role: "AI Integration Solutions Engineer",
    level: "Senior",
    coreTech: ["Python", "FastAPI", "Gemini API", "Google Cloud"]
  }
];

const DEFAULT_STACK: TargetStack = {
  role: "SharePoint & .NET Developer",
  level: "Senior",
  coreTech: ["SharePoint Online", "SPFx", ".NET / C#", "React"]
};

function loadSavedStack(): TargetStack {
  try {
    const saved = localStorage.getItem("nail_it_target_stack");
    if (saved) {
      const parsed: unknown = JSON.parse(saved);
      if (
        typeof parsed === "object" &&
        parsed !== null &&
        "role" in parsed &&
        typeof parsed.role === "string" &&
        "level" in parsed &&
        typeof parsed.level === "string" &&
        "coreTech" in parsed
      ) {
        const coreTech = parsed.coreTech;
        if (Array.isArray(coreTech) && coreTech.every((technology): technology is string => typeof technology === "string")) {
          return { role: parsed.role, level: parsed.level, coreTech };
        }
      }
    }
  } catch {
    // Continue with the default profile if browser storage is unavailable or invalid.
  }
  return DEFAULT_STACK;
}

export default function App() {
  const [targetStack, setTargetStack] = useState<TargetStack>(loadSavedStack);
  const [storageWarning, setStorageWarning] = useState<string | null>(null);

  const [activeTab, setActiveTab] = useState<"interview" | "coding" | "trivia" | "flashcards" | "cheat-sheet">("interview");
  
  // Show setup onboarding form on first load if no saved stack exists
  const [showSetupPanel, setShowSetupPanel] = useState<boolean>(() => {
    try {
      return localStorage.getItem("nail_it_target_stack_initialized") !== "true";
    } catch {
      return true;
    }
  });

  // Keep a local draft for the editing / customizing experience
  const [draftRole, setDraftRole] = useState(targetStack.role);
  const [draftLevel, setDraftLevel] = useState(targetStack.level);
  const [draftTechString, setDraftTechString] = useState(targetStack.coreTech.join(", "));

  // Triggered when applying a stack update
  const applyStack = (val: TargetStack) => {
    setTargetStack(val);
    setDraftRole(val.role);
    setDraftLevel(val.level);
    setDraftTechString(val.coreTech.join(", "));
    try {
      localStorage.setItem("nail_it_target_stack", JSON.stringify(val));
      localStorage.setItem("nail_it_target_stack_initialized", "true");
      setStorageWarning(null);
    } catch {
      setStorageWarning("Your profile is active for this session, but browser storage is unavailable so it could not be saved.");
    }
    setShowSetupPanel(false);
  };

  const handleCustomSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const parsedTech = draftTechString
      .split(",")
      .map((t) => t.trim())
      .filter((t) => t.length > 0);
    
    applyStack({
      role: draftRole.trim() || "Software Developer",
      level: draftLevel || "Senior",
      coreTech: parsedTech.length > 0 ? parsedTech : ["React", "TypeScript"]
    });
  };

  const menuItems = [
    { id: "interview", label: "Mock Interview", icon: MessageSquare, desc: "AI Screener" },
    { id: "coding", label: "Coding Challenges", icon: Code2, desc: "AI Code Review" },
    { id: "trivia", label: "Theoretical Trivia", icon: GraduationCap, desc: "Interactive Quiz" },
    { id: "flashcards", label: "Revision Flashcards", icon: Copy, desc: "Quick-Recall" },
    { id: "cheat-sheet", label: "Learning & Syllabuses", icon: BookOpen, desc: "Dynamic ReadMe" },
  ] as const;

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased flex flex-col" id="root-app-layout">
      {/* Dynamic Navigation Banner Bar */}
      <nav className="h-16 bg-white border-b border-slate-200 flex items-center justify-between px-6 sm:px-8 shrink-0 shadow-xs" id="global-navbar">
        <div className="flex items-center gap-3">
          <div className="w-10 h-10 bg-indigo-600 flex items-center justify-center rounded-lg shadow-sm shrink-0">
            <Sparkles className="w-5 h-5 text-white" />
          </div>
          <div>
            <h1 className="text-base sm:text-lg font-bold tracking-tight text-slate-800 uppercase">Nail It • Tech Interview Coach</h1>
            <p className="text-[10px] sm:text-xs text-indigo-600 font-semibold uppercase tracking-wider">Dynamic Full Stack Sandbox</p>
          </div>
        </div>
        <div className="flex items-center gap-3">
          <button
            onClick={() => setShowSetupPanel(true)}
            className="flex items-center gap-1.5 px-3 py-1.5 bg-slate-50 border border-slate-200 rounded-lg text-xs font-semibold hover:bg-slate-100 text-slate-700 cursor-pointer transition-colors"
          >
            <Settings className="w-3.5 h-3.5 text-indigo-600" />
            <span>Customize Stack</span>
          </button>
          <div className="w-8 h-8 rounded-full bg-indigo-50 border border-indigo-200 flex items-center justify-center text-xs font-bold text-indigo-700 shadow-3xs">
            {targetStack.level.substring(0,2)}
          </div>
        </div>
      </nav>

      {/* Main Dashboard Area */}
      <main className="flex-value max-w-7xl mx-auto w-full px-4 sm:px-6 lg:px-8 py-8 space-y-6 flex-1" id="dashboard-container">
        {storageWarning && (
          <p role="status" className="rounded-lg border border-amber-200 bg-amber-50 px-4 py-3 text-sm text-amber-900">
            {storageWarning}
          </p>
        )}
        
        {/* Onboarding Dialog Card overlay or Top Setup Panel */}
        {showSetupPanel && (
          <div className="bg-slate-900 text-white border border-slate-800 rounded-2xl p-6 sm:p-8 shadow-xl space-y-6 relative overflow-hidden" id="onboarding-setup-shield">
            <div className="absolute top-0 right-0 p-8 opacity-5 font-mono text-[140px] pointer-events-none font-bold">101</div>
            
            <div className="space-y-2 max-w-2xl">
              <span className="bg-indigo-500 text-white text-[10px] font-bold px-2.5 py-1 rounded-md uppercase tracking-wide">Setup Your Interview Context</span>
              <h2 className="text-2xl md:text-3xl font-bold font-sans tracking-tight text-white leading-tight">
                Welcome to Nail It! Let's tailor the complete curriculum.
              </h2>
              <p className="text-sm text-slate-350 leading-relaxed max-w-2xl">
                Choose an optimized industry profile preset below, or define your own custom target role and technologies. The entire simulator will immediately reprogram its mock interview bots, code compiler, MCQs, and revision readme files.
              </p>
            </div>

            {/* Presets Grid */}
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 border-b border-slate-800 pb-6" id="presets-panel">
              {STACK_PRESETS.map((preset, idx) => (
                <button
                  key={idx}
                  onClick={() => applyStack(preset)}
                  className="p-4 bg-slate-850/60 hover:bg-slate-800 border border-slate-800 hover:border-indigo-500/40 rounded-xl text-left transition-all group cursor-pointer"
                >
                  <span className="text-[10px] text-indigo-400 font-bold uppercase tracking-wider font-mono">Preset Profile</span>
                  <h4 className="text-sm font-bold text-white mt-1 group-hover:text-indigo-300 transition-colors">{preset.name}</h4>
                  <p className="text-[11px] text-slate-400 mt-1">
                    Job: {preset.level} {preset.role}
                  </p>
                  <div className="flex flex-wrap gap-1 mt-3">
                    {preset.coreTech.map((t, i) => (
                      <span key={i} className="text-[9px] bg-slate-900/60 border border-slate-800/40 text-slate-300 px-1.5 py-0.5 rounded">
                        {t}
                      </span>
                    ))}
                  </div>
                </button>
              ))}
            </div>

            {/* Manual Dynamic Custom form */}
            <form onSubmit={handleCustomSubmit} className="space-y-4 max-w-4xl" id="custom-syllabus-form">
              <h3 className="text-sm font-bold uppercase tracking-widest text-indigo-400">Option B: Configure Custom Setup</h3>
              <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
                <div className="space-y-1.5">
                  <label className="text-[11px] font-bold text-slate-450 uppercase font-mono block">Target Developer Role</label>
                  <input
                    type="text"
                    required
                    value={draftRole}
                    onChange={(e) => setDraftRole(e.target.value)}
                    placeholder="e.g. Android Kotlin Engineer"
                    className="w-full bg-slate-850 border border-slate-800 focus:border-indigo-500 rounded-lg p-3 text-sm focus:outline-hidden text-white placeholder:text-slate-500"
                  />
                </div>
                <div className="space-y-1.5">
                  <label className="text-[11px] font-bold text-slate-450 uppercase font-mono block">Experience / Seniority</label>
                  <select
                    value={draftLevel}
                    onChange={(e) => setDraftLevel(e.target.value)}
                    className="w-full bg-slate-850 border border-slate-800 focus:border-indigo-500 rounded-lg p-3 text-sm focus:outline-hidden text-white"
                  >
                    <option value="Associate">Junior / Associate</option>
                    <option value="Mid-Level">Mid-Level Developer</option>
                    <option value="Senior">Senior Developer</option>
                    <option value="Staff / Lead">Staff / Lead Engineer</option>
                  </select>
                </div>
                <div className="space-y-1.5">
                  <label className="text-[11px] font-bold text-slate-450 uppercase font-mono block">Interview Tech Subtopics (Comma Separated)</label>
                  <input
                    type="text"
                    required
                    value={draftTechString}
                    onChange={(e) => setDraftTechString(e.target.value)}
                    placeholder="e.g. Swift, SwiftUI, CoreData"
                    className="w-full bg-slate-850 border border-slate-800 focus:border-indigo-500 rounded-lg p-3 text-sm focus:outline-hidden text-white placeholder:text-slate-500"
                  />
                </div>
              </div>

              <div className="flex justify-between items-center pt-2">
                <button
                  type="button"
                  onClick={() => setShowSetupPanel(false)}
                  className="text-xs text-slate-400 hover:text-white"
                >
                  Cancel / Use Default
                </button>
                <button
                  type="submit"
                  className="px-6 py-3 bg-indigo-600 hover:bg-indigo-500 text-white font-bold text-sm rounded-lg transition-colors cursor-pointer"
                >
                  Build Custom Curriculum
                </button>
              </div>
            </form>
          </div>
        )}

        {/* Current Config Info Banner */}
        <div className="bg-white border border-slate-200 rounded-xl p-6 text-slate-800 shadow-sm flex flex-col md:flex-row md:items-center justify-between gap-6" id="header-intro-banner">
          <div className="space-y-2 max-w-2xl">
            <div className="flex items-center gap-2">
              <span className="bg-indigo-100 text-indigo-700 text-[10px] font-bold px-2.5 py-1 rounded-md uppercase tracking-wide">
                Target: {targetStack.level} {targetStack.role}
              </span>
            </div>
            <h2 className="text-lg md:text-xl font-bold font-sans text-slate-900 leading-snug">
              Prepare to excel at your {targetStack.role} technical evaluation
            </h2>
            <p className="text-xs md:text-sm text-slate-500 leading-relaxed font-normal">
              Practice interview questions, review code, and study with role-specific guides tailored to:{" "}
              <strong className="text-slate-700">{targetStack.coreTech.join(", ")}</strong>. Click "Customize Stack" in the navbar to change your focus at any time!
            </p>
          </div>

          <div className="shrink-0 p-4 bg-indigo-50/40 border border-indigo-100 rounded-lg max-w-xs space-y-1.5 shadow-3xs" id="config-reminder-tile">
            <div className="flex items-center gap-1.5 text-xs text-indigo-700 font-bold uppercase font-mono">
              <BadgeInfo className="h-4 w-4" /> Resilient Hybrid Core
            </div>
            <p className="text-[11px] text-slate-600 leading-relaxed font-normal">
              Fully active. In case of API rate-limits (429/503 tags), Nail It gracefully falls back onto beautiful pre-curated datasets so your mock sessions remain fully functional!
            </p>
          </div>
        </div>

        {/* Dynamic Navigation Tabs list */}
        <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-5 gap-3" id="navigation-tabs-list">
          {menuItems.map((item) => {
            const Icon = item.icon;
            const isActive = activeTab === item.id;
            return (
              <button
                key={item.id}
                onClick={() => setActiveTab(item.id)}
                className={`flex flex-col items-center text-center p-3.5 rounded-xl border-2 transition-all duration-200 cursor-pointer ${
                  isActive
                    ? "bg-white border-indigo-600 text-indigo-700 shadow-sm font-bold"
                    : "bg-slate-50 border-transparent hover:bg-slate-100/80 text-slate-500 hover:text-slate-800"
                }`}
                id={`nav-tab-btn-${item.id}`}
              >
                <Icon className={`h-5 w-5 mb-1.5 ${isActive ? "text-indigo-600" : "text-slate-400"}`} />
                <span className="text-xs font-bold leading-normal">{item.label}</span>
                <span className="text-[10px] text-slate-400 mt-0.5 font-sans font-normal">{item.desc}</span>
              </button>
            );
          })}
        </div>

        {/* Active tab content area */}
        <div className="transition-all duration-300" id="active-panel-container">
          {activeTab === "interview" && <InteractiveInterviewer targetStack={targetStack} />}
          {activeTab === "coding" && <CodingChallenges targetStack={targetStack} />}
          {activeTab === "trivia" && <TriviaQuiz targetStack={targetStack} />}
          {activeTab === "flashcards" && <FlashcardsView targetStack={targetStack} />}
          {activeTab === "cheat-sheet" && <CheatSheet targetStack={targetStack} />}
        </div>
      </main>

      {/* Bottom Control Bar */}
      <footer className="h-14 bg-white border-t border-slate-200 flex flex-col sm:flex-row items-center justify-between px-6 sm:px-8 py-3 sm:py-0 shrink-0 gap-2 sm:gap-0 mt-auto" id="bottom-footer">
        <div className="flex gap-4 text-[10px] font-bold uppercase tracking-widest text-slate-400">
          <span className="flex items-center gap-1.5">
            <span className="w-2 h-2 bg-indigo-500 rounded-full inline-block"></span>
            Simulator Stack: {targetStack.role}
          </span>
          <span className="hidden sm:inline">|</span>
          <span>Interview practice workspace</span>
        </div>
        <div className="flex gap-4 sm:gap-6 text-[11px] text-slate-500 font-semibold font-mono">
          <a href="https://react.dev" target="_blank" rel="noreferrer" className="hover:text-indigo-600 transition-colors">React API Docs</a>
          <a href="https://learn.microsoft.com/en-us/dotnet/csharp/" target="_blank" rel="noreferrer" className="hover:text-indigo-600 transition-colors">C# Reference</a>
          <button onClick={() => setShowSetupPanel(true)} className="hover:text-indigo-600 transition-colors">Reset Syllabus Setup</button>
        </div>
      </footer>
    </div>
  );
}
