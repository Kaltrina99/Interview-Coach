import { useState, useEffect } from "react";
import { Terminal, Lightbulb, Link, CheckCircle2, ChevronDown, ChevronRight, FileCode, Server, Share2, Clipboard, Download, RefreshCw, BookOpen, AlertCircle } from "lucide-react";
import { TargetStack } from "../types";
import Markdown from "react-markdown";

export default function CheatSheet({ targetStack }: { targetStack: TargetStack }) {
  const [panelMode, setPanelMode] = useState<"readme" | "cheatsheet">("readme");
  const [activeTab, setActiveTab] = useState<"spfx" | "dotnet" | "rest-graph">("spfx");
  const [expandedSection, setExpandedSection] = useState<string | null>("lifecycle");

  // Readme generator state
  const [readmeContents, setReadmeContents] = useState<string>("");
  const [isReadmeLoading, setIsReadmeLoading] = useState<boolean>(false);
  const [readmeError, setReadmeError] = useState<string | null>(null);
  const [copied, setCopied] = useState<boolean>(false);

  const fetchStudyGuide = async () => {
    setIsReadmeLoading(true);
    setReadmeError(null);
    try {
      const response = await fetch("/api/study-guide/generate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          role: targetStack.role,
          level: targetStack.level,
          technologies: targetStack.coreTech
        })
      });
      if (!response.ok) throw new Error("Could not construct dynamic learning ReadMe.");
      const data = await response.json();
      setReadmeContents(data.guide || "");
    } catch (err: any) {
      setReadmeError(err.message || "Failed to load dynamic study guide.");
    } finally {
      setIsReadmeLoading(false);
    }
  };

  useEffect(() => {
    fetchStudyGuide();
  }, [targetStack]);

  const handleCopy = () => {
    navigator.clipboard.writeText(readmeContents);
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  };

  const handleDownload = () => {
    const blob = new Blob([readmeContents], { type: "text/markdown" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `STUDY_GUIDE_${targetStack.role.toUpperCase().replace(/\s+/g, "_")}.md`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
  };

  const toggleSection = (id: string) => {
    setExpandedSection(expandedSection === id ? null : id);
  };

  const spfxItems = [
    {
      id: "lifecycle",
      title: "SPFx WebPart Lifecycle & Hooks",
      desc: "Crucial for understanding how custom web parts bootstrap and render inside modern SharePoint pages.",
      code: `// Modern React React.FC pattern inside SPFx WebPart
export default class MyCustomWebPart extends BaseClientSideWebPart<IMyCustomWebPartProps> {
  
  // 1. Initial async bootstrapping (pre-load APIs, configuration etc.)
  protected async onInit(): Promise<void> {
    await super.onInit();
    // Setup standard PnP JS query clients
    sp.setup({ spfxContext: this.context });
  }

  // 2. Main render lifecycle bridge
  public render(): void {
    const element: React.ReactElement<IMyReactProps> = React.createElement(
      MyReactComponent, {
        description: this.properties.description,
        context: this.context // Always inject context for SPHttpClient / HttpClient or GraphClient
      }
    );
    ReactDom.render(element, this.domElement);
  }

  // 3. Property Pane updates
  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    // Handle specific custom property pane triggers
  }
}`
    },
    {
      id: "sphttpclient",
      title: "Calling SharePoint REST APIs safely (SPHttpClient)",
      desc: "Using the built-in HttpClient is critical to ensure automated authorization headers (bearer/OAuth tokens) are handled securely without manual CORS configuration.",
      code: `import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

public async fetchListItems(siteUrl: string, listName: string): Promise<any[]> {
  const endpoint = \`\${siteUrl}/_api/web/lists/getbytitle('\${listName}')/items?$select=Id,Title,Created\`;
  
  const response: SPHttpClientResponse = await this.context.spHttpClient.get(
    endpoint,
    SPHttpClient.configurations.v1
  );

  if (!response.ok) {
    throw new Error(\`Failed to fetch SharePoint list: \${response.statusText}\`);
  }

  const json = await response.json();
  return json.value; // List items return as an array inside the 'value' property
}`
    },
    {
      id: "pnpjs",
      title: "PnP JS Query Essentials V3",
      desc: "The standard community-driven shorthand query library for SharePoint Online.",
      code: `import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

// Preferred lazy initialization inside an action handler or onInit
const sp = spfi().using(SPFx(this.context));

// Fetch and filter list items with lookup expansions
const items: any[] = await sp.web.lists.getByTitle("Projects")
  .items
  .select("Title", "AssignedTo/Title", "Status")
  .expand("AssignedTo")
  .filter("Status eq 'Active'")();`
    }
  ];

  const dotnetItems = [
    {
      id: "di",
      title: "ASP.NET Core Dependency Injection Lifetimes",
      desc: "One of the most frequently asked theoretical questions. Interviewers love testing your memory on this.",
      text: `• Transient: Created each time they are requested from the service provider. Best for lightweight, stateless services.
• Scoped: Created once per client request (connection). Ideal for Entity Framework DbContext instances.
• Singleton: Created the first time they are requested (or when ConfigureServices runs if specified) and remain constant throughout the app's entire lifespan. Must be completely thread-safe.

// Implementation example inside Program.cs (C# 10+)
var builder = WebApplication.CreateBuilder(args);

builder.Services.AddTransient<IEmailService, EmailService>();
builder.Services.AddScoped<IProjectRepository, EFProjectRepository>();
builder.Services.AddSingleton<ICacheManager, MemoryCacheManager>();`
    },
    {
      id: "asyncawait",
      title: "Avoid Async Deadlocks & Use ConfigureAwait",
      desc: "Critical C# performance logic to avoid blocking threads on synchronized tasks.",
      code: `// Bad C# Pattern (Can cause Thread Pool starvation and deadlocks in ASP.NET classic)
public ActionResult GetUserData() {
  var data = FetchFromSharePointAsync().Result; // NEVER use .Result or .Wait()
  return View(data);
}

// Good C# Pattern (Task-based asynchronous programming)
public async Task<IActionResult> GetUserDataAsync() {
  // Use ConfigureAwait(false) on libraries to prevent capturing context where possible
  var data = await FetchFromSharePointAsync().ConfigureAwait(false);
  return Ok(data);
}`
    },
    {
      id: "linq",
      title: "LINQ Deferred Execution",
      desc: "Know the difference between IQueryable (SQL-side filtering) and IEnumerable (In-Memory execution).",
      code: `// 1. Deferred Execution (No query is run yet; IQueryable generates SQL)
IQueryable<Employee> query = _context.Employees
    .Where(e => e.Department == "SharePoint")
    .OrderBy(e => e.LastName);

// 2. Immediate Execution (Query is executed now)
// Calling .ToList(), .ToArray(), .Count(), or iterating executes SQL
List<Employee> result = await query.ToListAsync();`
    }
  ];

  const restGraphItems = [
    {
      id: "msgraph",
      title: "Microsoft Graph vs SP Rest APIs",
      desc: "Know exactly when to choose which standard API.",
      text: `• Choose Microsoft Graph: When interacting with Microsoft 365 services universally, such as Azure AD Users, Teams, OneDrive files, Planner tasks, Outlook, and Microsoft 365 Groups.
• Choose SharePoint REST: When you need detailed, SharePoint-specific capabilities not yet exposed in Microsoft Graph, such as manipulating complex custom list item content types, calling legacy taxomony service endpoints, or configuring granular site collection permissions.

Standard MS Graph API calling pattern using SPFx MSGraphClient:
this.context.msGraphClientFactory
  .getClient("3") // Target API version
  .then((client: MSGraphClientV3): void => {
    client
      .api("/me/joinedTeams")
      .select("displayName,id")
      .get((error, response: any, rawResponse?: any) => {
        if (error) { console.error(error); return; }
        // Process Teams display names
      });
  });`
    }
  ];

  return (
    <div className="bg-white rounded-xl shadow-xs border border-slate-100 overflow-hidden" id="cheat-sheet-main">
      <div className="bg-slate-50 border-b border-slate-150 p-6 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <div className="flex items-center gap-3">
          <BookOpen className="h-6 w-6 text-indigo-600" id="cheat-sheet-header-icon" />
          <div>
            <h2 className="text-xl font-bold text-slate-900">Nail It Learning Hub & Reference</h2>
            <p className="text-sm text-slate-500">Ultimate knowledge builders: Dynamic revision ReadMe plus quick code references</p>
          </div>
        </div>

        {/* Panel Toggles */}
        <div className="flex bg-slate-200 p-1 rounded-lg self-start sm:self-auto shadow-3xs">
          <button
            onClick={() => setPanelMode("readme")}
            className={`px-3 py-1 text-xs font-bold rounded-md cursor-pointer transition-colors ${
              panelMode === "readme" ? "bg-white text-indigo-600 shadow-3xs" : "text-slate-600 hover:text-slate-900"
            }`}
          >
            Syllabus ReadMe
          </button>
          <button
            onClick={() => setPanelMode("cheatsheet")}
            className={`px-3 py-1 text-xs font-bold rounded-md cursor-pointer transition-colors ${
              panelMode === "cheatsheet" ? "bg-white text-indigo-600 shadow-3xs" : "text-slate-600 hover:text-slate-900"
            }`}
          >
            SPFx & .NET Code Lookup
          </button>
        </div>
      </div>

      {panelMode === "readme" ? (
        <div className="p-6 space-y-6" id="readme-panel">
          <div className="flex flex-wrap items-center justify-between gap-4 bg-indigo-50/50 p-4 rounded-xl border border-indigo-100">
            <div>
              <span className="text-xs font-bold uppercase tracking-wide text-indigo-600 font-mono block">🎯 CURRENT INTERVIEW SYLLABUS</span>
              <h3 className="text-sm font-bold text-slate-800 leading-snug">
                {targetStack.level} {targetStack.role} Revision Guide
              </h3>
              <p className="text-xs text-slate-500 mt-1">
                Custom compiled study notes matching: <strong className="text-slate-700">{targetStack.coreTech.join(", ")}</strong>
              </p>
            </div>
            
            <div className="flex items-center gap-2">
              <button
                onClick={fetchStudyGuide}
                disabled={isReadmeLoading}
                className="flex items-center gap-1 px-3 py-1.5 text-xs font-bold text-indigo-600 hover:bg-white border border-indigo-200 rounded-lg cursor-pointer transition-colors"
              >
                <RefreshCw className={`h-3 w-3 ${isReadmeLoading ? "animate-spin" : ""}`} />
                Re-Generate Study Plan
              </button>
              <button
                onClick={handleCopy}
                disabled={isReadmeLoading || !readmeContents}
                className="flex items-center gap-1 px-3 py-1.5 text-xs font-bold text-slate-700 hover:bg-white border border-slate-200 rounded-lg cursor-pointer transition-colors"
              >
                <Clipboard className="h-3 o w-3" />
                {copied ? "Copied!" : "Copy MD"}
              </button>
              <button
                onClick={handleDownload}
                disabled={isReadmeLoading || !readmeContents}
                className="flex items-center gap-1 px-3 py-1.5 text-xs font-bold text-slate-700 hover:bg-white border border-slate-200 rounded-lg cursor-pointer transition-colors"
              >
                <Download className="h-3 w-3" />
                Download README.md
              </button>
            </div>
          </div>

          {isReadmeLoading ? (
            <div className="py-20 text-center flex flex-col items-center justify-center gap-3">
              <RefreshCw className="h-8 w-8 text-indigo-600 animate-spin" />
              <p className="text-xs font-bold text-slate-500 uppercase font-mono">DRAFTING YOUR COMPREHENSIVE LEARNING PROTOCOLS...</p>
            </div>
          ) : readmeError ? (
            <div className="p-4 bg-rose-50 border border-rose-100 text-rose-800 rounded-lg text-xs flex items-center gap-2">
              <AlertCircle className="h-4 w-4 shrink-0" />
              <span>{readmeError}</span>
            </div>
          ) : (
            <div className="bg-slate-50/50 border border-slate-200 rounded-xl p-6 overflow-auto max-h-[600px] leading-relaxed prose prose-indigo max-w-none prose-sm" id="readme-markdown-box">
              <div className="markdown-body">
                <Markdown>{readmeContents}</Markdown>
              </div>
            </div>
          )}
        </div>
      ) : (
        <div id="cheat-sheet-panel-mode">
          <div className="flex border-b border-slate-200">
            <button
              onClick={() => { setActiveTab("spfx"); setExpandedSection("lifecycle"); }}
              className={`flex-1 py-3 text-sm font-semibold border-b-2 transition-colors ${
                activeTab === "spfx"
                  ? "border-indigo-600 text-indigo-600 bg-indigo-50/20"
                  : "border-transparent text-slate-600 hover:text-slate-900"
              }`}
            >
              SPFx (React & TypeScript)
            </button>
            <button
              onClick={() => { setActiveTab("dotnet"); setExpandedSection("di"); }}
              className={`flex-1 py-3 text-sm font-semibold border-b-2 transition-colors ${
                activeTab === "dotnet"
                  ? "border-indigo-600 text-indigo-600 bg-indigo-50/20"
                  : "border-transparent text-slate-600 hover:text-slate-900"
              }`}
            >
              .NET / C# CLR Core
            </button>
            <button
              onClick={() => { setActiveTab("rest-graph"); setExpandedSection("msgraph"); }}
              className={`flex-1 py-3 text-sm font-semibold border-b-2 transition-colors ${
                activeTab === "rest-graph"
                  ? "border-indigo-600 text-indigo-600 bg-indigo-50/20"
                  : "border-transparent text-slate-600 hover:text-slate-900"
              }`}
            >
              Microsoft Graph & REST API
            </button>
          </div>

          <div className="p-6 space-y-4">
            {activeTab === "spfx" &&
              spfxItems.map((item) => (
                <div key={item.id} className="border border-slate-100 rounded-lg overflow-hidden">
                  <button
                    onClick={() => toggleSection(item.id)}
                    className="w-full flex items-center justify-between p-4 bg-slate-50/50 hover:bg-slate-50 text-left transition-colors"
                  >
                    <div className="flex items-center gap-2">
                      <FileCode className="h-5 w-5 text-indigo-500" />
                      <span className="font-semibold text-slate-800">{item.title}</span>
                    </div>
                    {expandedSection === item.id ? <ChevronDown className="h-5 w-5 text-slate-400" /> : <ChevronRight className="h-5 w-5 text-slate-400" />}
                  </button>
                  {expandedSection === item.id && (
                    <div className="p-4 bg-white space-y-3">
                      <p className="text-sm text-slate-600">{item.desc}</p>
                      <pre className="p-4 bg-slate-900 text-slate-100 rounded-lg text-xs font-mono overflow-auto max-h-96">
                        {item.code}
                      </pre>
                    </div>
                  )}
                </div>
              ))}

            {activeTab === "dotnet" &&
              dotnetItems.map((item) => (
                <div key={item.id} className="border border-slate-100 rounded-lg overflow-hidden">
                  <button
                    onClick={() => toggleSection(item.id)}
                    className="w-full flex items-center justify-between p-4 bg-slate-50/50 hover:bg-slate-50 text-left transition-colors"
                  >
                    <div className="flex items-center gap-2">
                      <Server className="h-5 w-5 text-emerald-500" />
                      <span className="font-semibold text-slate-800">{item.title}</span>
                    </div>
                    {expandedSection === item.id ? <ChevronDown className="h-5 w-5 text-slate-400" /> : <ChevronRight className="h-5 w-5 text-slate-400" />}
                  </button>
                  {expandedSection === item.id && (
                    <div className="p-4 bg-white space-y-3">
                      <p className="text-sm text-slate-600">{item.desc}</p>
                      {item.text && (
                        <div className="p-3 bg-emerald-50/30 text-emerald-900 rounded-lg text-sm whitespace-pre-line leading-relaxed border border-emerald-50">
                          {item.text}
                        </div>
                      )}
                      {item.code && (
                        <pre className="p-4 bg-slate-900 text-slate-100 rounded-lg text-xs font-mono overflow-auto max-h-96">
                          {item.code}
                        </pre>
                      )}
                    </div>
                  )}
                </div>
              ))}

            {activeTab === "rest-graph" &&
              restGraphItems.map((item) => (
                <div key={item.id} className="border border-slate-100 rounded-lg overflow-hidden">
                  <button
                    onClick={() => toggleSection(item.id)}
                    className="w-full flex items-center justify-between p-4 bg-slate-50/50 hover:bg-slate-50 text-left transition-colors"
                  >
                    <div className="flex items-center gap-2">
                      <Share2 className="h-5 w-5 text-blue-500" />
                      <span className="font-semibold text-slate-800">{item.title}</span>
                    </div>
                    {expandedSection === item.id ? <ChevronDown className="h-5 w-5 text-slate-400" /> : <ChevronRight className="h-5 w-5 text-slate-400" />}
                  </button>
                  {expandedSection === item.id && (
                    <div className="p-4 bg-white space-y-3">
                      <p className="text-sm text-slate-600">{item.desc}</p>
                      {item.text && (
                        <div className="p-3 bg-blue-50/30 text-blue-900 rounded-lg text-sm whitespace-pre-line leading-relaxed border border-blue-50">
                          {item.text}
                        </div>
                      )}
                    </div>
                  )}
                </div>
              ))}
          </div>
        </div>
      )}

      <div className="p-4 bg-indigo-50 border-t border-indigo-100 flex items-start gap-3 m-6 rounded-lg">
        <Lightbulb className="h-5 w-5 text-indigo-600 shrink-0 mt-0.5" />
        <div className="text-xs text-indigo-900 space-y-1">
          <p className="font-bold">Pro Interview Tip:</p>
          <p>If you're asked about database operations in SharePoint, remember: **never** attempt direct SQL writes into the underlying content databases! This violates Microsoft Support guarantees. Always use CSOM, REST client APIs, PnP libraries, or Graph endpoints.</p>
        </div>
      </div>
    </div>
  );
}
