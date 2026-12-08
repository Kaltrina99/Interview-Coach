import { useState, useEffect, useRef } from "react";
import { CodeChallenge, CodeGradingResult, TargetStack } from "../types";
import { Code, Terminal, AlertTriangle, CheckCircle2, RefreshCw, Eye, Lightbulb, Play } from "lucide-react";

const INITIAL_CHALLENGES: Record<string, CodeChallenge> = {
  ".NET / C#": {
    id: "di-task",
    title: "Write an Async LINQ Filtering Method",
    category: ".NET / C#",
    prompt: "Implement an asynchronous method named 'GetActiveUsersWithEmailsAsync' that queries an IQueryable<User> database context, filters only active users (IsActive is true), orders them alphabetically by LastName, selects only their Email string, and executes asynchronously. Handle null inputs by returning an empty list.",
    starterCode: `using System;
using System.Linq;
using System.Collections.Generic;
using System.Threading.Tasks;
using Microsoft.EntityFrameworkCore;

public class User {
    public int Id { get; set; }
    public string FirstName { get; set; }
    public string LastName { get; set; }
    public string Email { get; set; }
    public bool IsActive { get; set; }
}

public class UserService {
    // WRITE YOUR SOLUTION IN THE METHOD BELOW
    public async Task<List<string>> GetActiveUsersWithEmailsAsync(IQueryable<User> source) {
        
    }
}`,
    expectedBehavior: "Expected input: IQueryable<User> DB set.\nExpected output: Task<List<string>> containing Emails in alphabetical order."
  },
  "SharePoint / SPFx": {
    id: "spfx-task",
    title: "Retrieve List Item Count via SPHttpClient",
    category: "SharePoint / SPFx",
    prompt: "Write a React component hook snippet using TypeScript inside an SPFx application. Finish the 'fetchProductCount' method to call the SharePoint REST endpoint/_api/web/lists/getbytitle('Products')/items in order to extract and return the total count of list items. Use the injected SPHttpClient. Handle failure gracefully.",
    starterCode: `import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

interface ISPItemCountService {
  fetchProductCount(siteUrl: string, spHttpClient: SPHttpClient): Promise<number>;
}

export class ProductService implements ISPItemCountService {
  
  public async fetchProductCount(siteUrl: string, spHttpClient: SPHttpClient): Promise<number> {
    const endpoint = \`\${siteUrl}/_api/web/lists/getbytitle('Products')/items\`;
    // FINISH THE IMPLEMENTATION HERE:
    
  }
}`,
    expectedBehavior: "Expected input: siteUrl string, SPHttpClient class client.\nExpected output: Promise<number> equal to response list array length."
  }
};

export default function CodingChallenges({ targetStack }: { targetStack: TargetStack }) {
  const categories = targetStack.coreTech;
  const [selectedCategory, setSelectedCategory] = useState<string>(categories[0] || "React");

  // Sync selectedCategory when the technology stack changes
  useEffect(() => {
    if (categories.length > 0) {
      setSelectedCategory(categories[0]);
    }
  }, [targetStack]);

  const [challenge, setChallenge] = useState<CodeChallenge>({
    id: "general-task",
    title: "Write a high-performance filtering method",
    category: categories[0] || "React",
    prompt: "Implement a robust async filtering method that processes a dataset, handles potential null checks, and filters elements efficiently based on dynamic inputs. Dispose of standard network handles, and optimize operations.",
    starterCode: `// WRITE YOUR SOLUTION BELOW:\nexport async function computeFilters(dataSet: any[]) {\n  // TODO: Finish filtering code\n}`,
    expectedBehavior: "Expected input: dataset array. Expected output: filtered output matching target conditions."
  });
  
  // Terminal inputs
  const [userCode, setUserCode] = useState("");
  const [lineCount, setLineCount] = useState(1);
  const [isGenerating, setIsGenerating] = useState(false);
  const [isGrading, setIsGrading] = useState(false);
  const [errorStatus, setErrorStatus] = useState<string | null>(null);
  
  // Grading responses
  const [gradingResult, setGradingResult] = useState<CodeGradingResult | null>(null);
  const [activeTab, setActiveTab] = useState<"result" | "code" | "notes">("result");

  const textareaRef = useRef<HTMLTextAreaElement>(null);

  // Initialize selected challenge
  useEffect(() => {
    const defaultChallenge = INITIAL_CHALLENGES[selectedCategory];
    if (defaultChallenge) {
      setChallenge(defaultChallenge);
      setUserCode(defaultChallenge.starterCode);
    } else {
      setChallenge({
        id: `custom-task-${selectedCategory}`,
        title: `Implement a Custom ${selectedCategory} Solution`,
        category: selectedCategory,
        prompt: `Write a robust, production-strength logic snippet in ${selectedCategory} addressing data filtering, state management, or API handling. Check for resource leaks and complete compiling requirements.`,
        starterCode: `// Write your custom ${selectedCategory} implementation below:\nfunction processSolution() {\n  // TODO: Add details\n}`,
        expectedBehavior: `Syntactically correct compilation and clean execution matching standard ${selectedCategory} targets.`
      });
      setUserCode(`// Write your custom ${selectedCategory} implementation below:\nfunction processSolution() {\n  // TODO: Add details\n}`);
    }
    setGradingResult(null);
    setErrorStatus(null);
  }, [selectedCategory, targetStack]);

  // Handle line numbering
  useEffect(() => {
    const lines = userCode.split("\n").length;
    setLineCount(lines || 1);
  }, [userCode]);

  const generateAIChallenge = async () => {
    setIsGenerating(true);
    setErrorStatus(null);
    setGradingResult(null);
    try {
      const response = await fetch("/api/code/challenge", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          category: selectedCategory,
          role: targetStack.role,
          level: targetStack.level,
          technologies: targetStack.coreTech
        })
      });

      if (!response.ok) {
        const errJson = await response.json();
        throw new Error(errJson.error || "Failed to trigger live challenge gen.");
      }

      const data = await response.json();
      if (data.title) {
        const newChallenge: CodeChallenge = {
          id: `ai-challenge-${Date.now()}`,
          category: selectedCategory,
          title: data.title,
          prompt: data.prompt,
          starterCode: data.starterCode,
          expectedBehavior: data.expectedBehavior
        };
        setChallenge(newChallenge);
        setUserCode(data.starterCode);
      } else {
        throw new Error("Invalid challenge layout received.");
      }
    } catch (err: any) {
      setErrorStatus(err.message || "Failed to call AI code challenge module.");
    } finally {
      setIsGenerating(false);
    }
  };

  const gradeImplementation = async () => {
    setIsGrading(true);
    setErrorStatus(null);
    try {
      const response = await fetch("/api/code/grade", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          challengeTitle: challenge.title,
          starterCode: challenge.starterCode,
          userCode: userCode,
          category: selectedCategory,
          role: targetStack.role,
          level: targetStack.level,
          technologies: targetStack.coreTech
        })
      });

      if (!response.ok) {
        const errJson = await response.json();
        throw new Error(errJson.error || "Grading module rejected the syntax.");
      }

      const data = await response.json();
      setGradingResult({
        score: data.score,
        compiled: data.compiled,
        issues: data.issues || [],
        strengths: data.strengths || [],
        optimizedCode: data.optimizedCode || "",
        explanation: data.explanation || ""
      });
      setActiveTab("result");
    } catch (err: any) {
      setErrorStatus(err.message || "Failed to submit and compile your code.");
    } finally {
      setIsGrading(false);
    }
  };

  const resetCurrentCode = () => {
    setUserCode(challenge.starterCode);
    setGradingResult(null);
    setErrorStatus(null);
  };

  return (
    <div className="bg-white rounded-xl shadow-xs border border-slate-100 p-6 space-y-6" id="coding-playground-main">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div>
          <h2 className="text-xl font-bold text-slate-900">Coding Challenge Review</h2>
          <p className="text-sm text-slate-500">Practice interview challenges and receive AI-assisted feedback. Submitted code is reviewed, not executed.</p>
        </div>
        <button
          onClick={generateAIChallenge}
          disabled={isGenerating}
          className="flex items-center gap-2 px-4 py-2 text-xs font-semibold text-indigo-600 bg-indigo-50 hover:bg-indigo-100 disabled:bg-slate-100 disabled:text-slate-400 rounded-lg transition-colors cursor-pointer"
          id="btn-code-generate"
        >
          <RefreshCw className={`h-4 w-4 ${isGenerating ? "animate-spin" : ""}`} />
          {isGenerating ? "Cooking Custom Task..." : "Generate Custom AI Challenge"}
        </button>
      </div>

      {errorStatus && (
        <div role="alert" className="p-3 bg-rose-50 border border-rose-100 text-rose-800 rounded-lg text-xs flex items-center gap-2">
          <AlertTriangle className="h-4 w-4 shrink-0" />
          <span>{errorStatus}</span>
        </div>
      )}

      {/* Category Tabs */}
      <div className="flex gap-2">
        {categories.map((cat) => (
          <button
            key={cat}
            onClick={() => setSelectedCategory(cat)}
            className={`px-3 py-1.5 text-xs font-semibold rounded-lg transition-colors ${
              selectedCategory === cat
                ? "bg-slate-950 text-white"
                : "bg-slate-100 text-slate-600 hover:bg-slate-200"
            }`}
            id={`code-cat-${cat.replace(/\s+/g, '-').replace('/', '')}`}
          >
            {cat}
          </button>
        ))}
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6" id="playground-workspace">
        {/* Challenge Prompt Description card */}
        <div className="lg:col-span-5 space-y-4">
          <div className="p-5 bg-slate-50 border border-slate-200/60 rounded-xl space-y-4">
            <div className="flex items-center gap-2 text-sm font-bold text-slate-700">
              <Code className="h-4 w-4 text-indigo-500" />
              <span>{challenge.title}</span>
            </div>
            
            <p className="text-sm text-slate-600 leading-relaxed font-normal">
              {challenge.prompt}
            </p>

            <div className="border-t border-slate-200 pt-3 space-y-2">
              <span className="text-xs font-bold text-slate-400 block uppercase font-mono">ACCEPTANCE BEHAVIOR</span>
              <div className="p-2.5 bg-slate-100 text-slate-600 text-xs rounded font-mono leading-relaxed whitespace-pre-wrap">
                {challenge.expectedBehavior}
              </div>
            </div>
          </div>

          <div className="p-4 bg-yellow-50/20 border border-yellow-100 rounded-xl flex items-start gap-2.5">
            <Lightbulb className="h-5 w-5 text-yellow-600 shrink-0 mt-0.5" />
            <div className="text-xs text-slate-700 space-y-1">
              <span className="font-bold text-yellow-800">Exam Reminder:</span>
              <p>Be sure to implement robust boundary checking (argument validation), handle async contexts safely (no blocked results), and add proper resource cleanups when relevant!</p>
            </div>
          </div>
        </div>

        {/* Code terminal block */}
        <div className="lg:col-span-7 flex flex-col space-y-4">
          <div className="flex justify-between items-center text-xs text-slate-400 font-bold px-1 uppercase font-mono">
            <span>TERMINAL EDITOR</span>
            <button
              onClick={resetCurrentCode}
              className="text-slate-500 hover:text-indigo-600 transition-colors"
              id="btn-code-reset"
            >
              Reset Starter Code
            </button>
          </div>

          <div className="relative border border-slate-800 rounded-xl bg-slate-950 flex overflow-hidden min-h-[350px] max-h-[500px] shadow-lg" id="ide-terminal">
            {/* Gutter Line Numbers */}
            <div className="select-none bg-slate-900 border-r border-slate-800 text-slate-600 p-4 text-right text-xs font-mono w-12 flex flex-col pt-4">
              {Array.from({ length: Math.max(lineCount, 1) }).map((_, i) => (
                <div key={i} className="leading-6 h-6">{i + 1}</div>
              ))}
            </div>

            {/* Editing field */}
            <textarea
              ref={textareaRef}
              value={userCode}
              onChange={(e) => setUserCode(e.target.value)}
              spellCheck={false}
              className="w-full bg-transparent text-slate-100 p-4 font-mono text-xs focus:outline-hidden leading-6 resize-none h-full overflow-auto"
              id="interactive-ide-textarea"
            />
          </div>

          <div className="flex justify-end gap-3" id="compilation-action-bar">
            <button
              onClick={gradeImplementation}
              disabled={isGrading || !userCode.trim()}
              className="flex items-center gap-2 px-6 py-2.5 bg-indigo-600 hover:bg-indigo-700 disabled:bg-slate-100 disabled:text-slate-400 text-white rounded-lg text-sm font-bold transition-all shadow-sm cursor-pointer"
              id="btn-code-grade"
            >
              <Play className="h-4 w-4" />
              {isGrading ? "Reviewing Code..." : "Submit for AI Review"}
            </button>
          </div>
        </div>
      </div>

      {/* AI Review Outcome details */}
      {gradingResult && (
        <div className="border border-slate-200 rounded-xl overflow-hidden mt-6" id="grading-output-deck">
          <div className="bg-slate-50 border-b border-slate-200 p-4 flex flex-col md:flex-row md:items-center justify-between gap-4">
            <div className="flex items-center gap-3">
              <span className={`px-2.5 py-1 text-xs font-bold rounded-full ${
                gradingResult.score >= 80 ? "bg-emerald-100 text-emerald-800" :
                gradingResult.score >= 60 ? "bg-yellow-100 text-yellow-800" : "bg-rose-100 text-rose-800"
              }`} id="code-grading-performance-score">
                AI Rating Score: {gradingResult.score} / 100
              </span>
              <span className="text-xs text-slate-500 font-semibold font-mono">
                AI syntax assessment: {gradingResult.compiled ? "No obvious syntax issues" : "Potential syntax issues"}
              </span>
            </div>

            <div className="flex border border-slate-200 rounded-lg p-0.5 bg-white text-xs">
              <button
                onClick={() => setActiveTab("result")}
                className={`px-3 py-1.5 font-bold rounded-md ${activeTab === "result" ? "bg-slate-900 text-white" : "text-slate-600 hover:text-slate-900"}`}
                id="tab-view-results"
              >
                Review Breakdown
              </button>
              <button
                onClick={() => setActiveTab("code")}
                className={`px-3 py-1.5 font-bold rounded-md ${activeTab === "code" ? "bg-slate-900 text-white" : "text-slate-600 hover:text-slate-900"}`}
                id="tab-view-model"
              >
                Model Answer
              </button>
              <button
                onClick={() => setActiveTab("notes")}
                className={`px-3 py-1.5 font-bold rounded-md ${activeTab === "notes" ? "bg-slate-900 text-white" : "text-slate-600 hover:text-slate-900"}`}
                id="tab-view-walkthrough"
              >
                Detailed Explanation
              </button>
            </div>
          </div>

          <div className="p-6 bg-white" id="grading-inner-panels">
            {activeTab === "result" && (
              <div className="grid grid-cols-1 md:grid-cols-2 gap-6 leading-relaxed text-sm">
                {/* Strengths Column */}
                <div className="space-y-3">
                  <h4 className="flex items-center gap-1.5 text-emerald-700 font-bold uppercase tracking-wider text-xs font-mono">
                    <CheckCircle2 className="h-4 w-4" /> Code Strengths
                  </h4>
                  {gradingResult.strengths.length > 0 ? (
                    <ul className="space-y-2 list-disc pl-5 text-slate-600">
                      {gradingResult.strengths.map((str, i) => (
                        <li key={i}>{str}</li>
                      ))}
                    </ul>
                  ) : (
                    <span className="text-slate-400 italic">No standout strengths detected.</span>
                  )}
                </div>

                {/* Refactoring suggestions */}
                <div className="space-y-3">
                  <h4 className="flex items-center gap-1.5 text-rose-700 font-bold uppercase tracking-wider text-xs font-mono">
                    <AlertTriangle className="h-4 w-4" /> Performance or Logic Gaps
                  </h4>
                  {gradingResult.issues.length > 0 ? (
                    <ul className="space-y-2 list-disc pl-5 text-slate-600">
                      {gradingResult.issues.map((iss, i) => (
                        <li key={i} className="decoration-none">{iss}</li>
                      ))}
                    </ul>
                  ) : (
                    <span className="text-emerald-600 font-medium italic">Perfect implementation syntax! No security or speed gaps.</span>
                  )}
                </div>
              </div>
            )}

            {activeTab === "code" && (
              <div className="space-y-3">
                <div className="flex justify-between items-center">
                  <span className="text-xs font-bold text-slate-400 font-mono">REFACTORED OPTIMAL BLOCK</span>
                </div>
                <pre className="p-4 bg-slate-900 text-slate-100 rounded-xl text-xs font-mono overflow-auto max-h-96">
                  {gradingResult.optimizedCode}
                </pre>
              </div>
            )}

            {activeTab === "notes" && (
              <div className="prose max-w-none text-slate-700 leading-relaxed text-sm whitespace-pre-line">
                {gradingResult.explanation}
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
}
