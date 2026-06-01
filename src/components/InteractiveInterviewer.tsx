import { useState, useEffect } from "react";
import { InterviewSession, QuestionHistoryItem, TargetStack } from "../types";
import { MessageSquare, RefreshCw, Send, CheckCircle, Award, Star, BookOpen, AlertCircle, ChevronRight, CornerDownRight } from "lucide-react";
import Markdown from "react-markdown";

export default function InteractiveInterviewer({ targetStack }: { targetStack: TargetStack }) {
  const topics = ["Full Interview", ...targetStack.coreTech];
  
  const [session, setSession] = useState<InterviewSession>({
    topic: "Full Interview",
    currentQuestion: "",
    round: 0,
    history: [],
    isLoading: false
  });

  const [currentHint, setCurrentHint] = useState("");
  const [currentSubtopic, setCurrentSubtopic] = useState("");
  const [userAnswer, setUserAnswer] = useState("");
  const [isEvaluating, setIsEvaluating] = useState(false);
  
  const [lastFeedback, setLastFeedback] = useState<{
    score: number;
    feedback: string;
    optimalAnswer: string;
    criticalKeywords: string[];
  } | null>(null);

  const [errorStatus, setErrorStatus] = useState<string | null>(null);

  // Trigger first question
  const fetchNextQuestion = async (selectedTopic = session.topic, restart = false) => {
    setSession((p) => ({ ...p, isLoading: true }));
    setErrorStatus(null);
    setLastFeedback(null);
    setUserAnswer("");

    const roundCount = restart ? 1 : session.round + 1;
    const currentHistory = restart ? [] : session.history;

    try {
      const response = await fetch("/api/interview/start", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          topic: selectedTopic,
          history: currentHistory,
          role: targetStack.role,
          level: targetStack.level,
          technologies: targetStack.coreTech
        })
      });

      if (!response.ok) {
        const errJson = await response.json();
        throw new Error(errJson.error || "Failed to contact interviewer.");
      }

      const data = await response.json();
      setSession((prev) => ({
        ...prev,
        topic: selectedTopic,
        currentQuestion: data.question || `Tell me about your experience working with ${selectedTopic === "Full Interview" ? targetStack.role : selectedTopic}.`,
        round: roundCount,
        history: currentHistory,
        isLoading: false
      }));

      setCurrentHint(data.hint || "");
      setCurrentSubtopic(data.focusSubtopic || "");
    } catch (err: any) {
      setErrorStatus(err.message || "Interviewer was interrupted.");
      setSession((p) => ({ ...p, isLoading: false }));
    }
  };

  // Launch mock on mount or parameter changes
  useEffect(() => {
    fetchNextQuestion("Full Interview", true);
  }, [targetStack]);

  const handleTopicChange = (newTopic: string) => {
    fetchNextQuestion(newTopic, true);
  };

  const submitCandidateAnswer = async () => {
    if (!userAnswer.trim()) return;
    setIsEvaluating(true);
    setErrorStatus(null);

    try {
      const response = await fetch("/api/interview/evaluate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          question: session.currentQuestion,
          userAnswer: userAnswer,
          topic: session.topic,
          role: targetStack.role,
          level: targetStack.level,
          technologies: targetStack.coreTech
        })
      });

      if (!response.ok) {
        const errJson = await response.json();
        throw new Error(errJson.error || "Failed to compute evaluation scoring.");
      }

      const data = await response.json();
      setLastFeedback({
        score: data.score,
        feedback: data.feedback,
        optimalAnswer: data.optimalAnswer,
        criticalKeywords: data.criticalKeywords || []
      });

      // Append to local history for multi-turn conversational persistence
      const historyItem: QuestionHistoryItem = {
        question: session.currentQuestion,
        userAnswer: userAnswer,
        score: data.score,
        feedback: data.feedback,
        optimalAnswer: data.optimalAnswer
      };

      setSession((prev) => ({
        ...prev,
        history: [...prev.history, historyItem]
      }));

    } catch (err: any) {
      setErrorStatus(err.message || "Failed to submit answer context.");
    } finally {
      setIsEvaluating(false);
    }
  };

  const averageScore = session.history.length > 0
    ? Math.round(session.history.reduce((acc, h) => acc + h.score, 0) / session.history.length)
    : 0;

  return (
    <div className="bg-white rounded-xl shadow-xs border border-slate-100 p-6 space-y-6" id="interviewer-main">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div>
          <h2 className="text-xl font-bold text-slate-900">AI Mock Interview Simulator</h2>
          <p className="text-sm text-slate-500">Practice live technical interviews verbally or typed, powered by Gemini 3.5</p>
        </div>
        
        {session.history.length > 0 && (
          <div className="p-2.5 bg-indigo-50/50 border border-indigo-100 rounded-lg flex items-center gap-2 text-xs text-indigo-900 font-semibold" id="score-summary">
            <Award className="h-4 w-4 text-indigo-600" />
            <span>Average Score: <strong className="text-indigo-700">{averageScore}%</strong> ({session.history.length} round answered)</span>
          </div>
        )}
      </div>

      {errorStatus && (
        <div className="p-3 bg-rose-50 border border-rose-100 text-rose-800 rounded-lg text-xs flex items-center gap-2">
          <AlertCircle className="h-4 w-4 shrink-0" />
          <span>{errorStatus}</span>
        </div>
      )}

      {/* Select active interviewer personality or topic filter */}
      <div className="flex flex-wrap gap-2" id="interviewer-topics-container">
        {topics.map((t) => (
          <button
            key={t}
            onClick={() => handleTopicChange(t)}
            className={`px-3 py-1.5 text-xs font-semibold rounded-lg transition-colors cursor-pointer ${
              session.topic === t
                ? "bg-slate-950 text-white"
                : "bg-slate-100 text-slate-600 hover:bg-slate-200"
            }`}
            id={`interviewer-topic-${t.replace(/\s+/g, '-').replace('/', '')}`}
          >
            {t}
          </button>
        ))}
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6" id="interviewer-workspace">
        {/* Current Round Question and user input column */}
        <div className="lg:col-span-7 space-y-4">
          <div className="p-5 bg-gradient-to-br from-indigo-50/20 to-slate-50 border-2 border-indigo-600/10 rounded-xl space-y-4 relative overflow-hidden" id="active-question-card">
            <div className="flex justify-between items-center text-xs font-semibold font-mono text-slate-400">
              <span className="flex items-center gap-1.5 text-indigo-600">
                <MessageSquare className="h-3.5 w-3.5" /> SCREENING ROUND {session.round}
              </span>
              {currentSubtopic && <span className="p-1 px-2 bg-indigo-50 rounded text-indigo-700 font-bold uppercase">{currentSubtopic}</span>}
            </div>

            {session.isLoading ? (
              <div className="py-8 text-center flex flex-col items-center justify-center gap-2">
                <RefreshCw className="h-7 w-7 text-indigo-600 animate-spin" />
                <span className="text-xs text-slate-500 font-semibold uppercase">The screen manager is formulating a targeted challenge...</span>
              </div>
            ) : (
              <div className="space-y-3">
                <p className="text-base font-extrabold text-slate-900 leading-relaxed">
                  {session.currentQuestion || "Formulating..."}
                </p>
                {currentHint && (
                  <p className="text-xs text-indigo-700 italic flex items-center gap-1">
                    <Star className="h-3.5 p-0.5 fill-indigo-100 stroke-[3px]" /> Hint: {currentHint}
                  </p>
                )}
              </div>
            )}
          </div>

          {/* User Answer Field */}
          <div className="space-y-2">
            <span className="text-xs font-bold text-slate-400 uppercase font-mono px-1">CANDIDATE ANSWER INPUT</span>
            <textarea
              value={userAnswer}
              onChange={(e) => setUserAnswer(e.target.value)}
              disabled={isEvaluating || session.isLoading}
              placeholder="Input your technical explanation or conceptual overview. Give code examples if they show best practices!"
              style={{ minHeight: "150px" }}
              className="w-full bg-white border border-slate-200 rounded-xl p-4 text-sm focus:outline-hidden focus:border-indigo-600 transition-colors placeholder:text-slate-350 shadow-xs"
              id="interviewer-user-answer-textarea"
            />
          </div>

          <div className="flex justify-end gap-3" id="interviewer-actions">
            <button
              onClick={() => fetchNextQuestion(session.topic, false)}
              className="px-4 py-2 text-xs font-semibold text-slate-600 hover:text-slate-900"
              id="btn-skip-question"
            >
              Skip Question
            </button>
            <button
              onClick={submitCandidateAnswer}
              disabled={isEvaluating || session.isLoading || !userAnswer.trim()}
              className="flex items-center gap-1.5 px-6 py-2.5 bg-slate-950 hover:bg-slate-900 text-white disabled:bg-slate-100 disabled:text-slate-400 rounded-lg text-sm font-bold transition-colors cursor-pointer"
              id="btn-submit-answer"
            >
              <Send className="h-4 w-4" />
              {isEvaluating ? "Scoring Response..." : "Submit Answer"}
            </button>
          </div>
        </div>

        {/* Evaluation scorecard column */}
        <div className="lg:col-span-5 space-y-4" id="feedback-sidebar">
          {session.history.length === 0 && !isEvaluating && (
            <div className="border border-dashed border-slate-200 rounded-xl p-8 text-center text-slate-400 space-y-3">
              <BookOpen className="h-10 w-10 text-slate-300 mx-auto" />
              <div className="text-sm">
                <p className="font-semibold text-slate-500">Awaiting your response</p>
                <p className="text-xs text-slate-400 leading-normal mt-1">Submit your explanation in the input panel, and the interviewer will instantly score your domain knowledge, pinpoint keyword gaps, and provide model solutions!</p>
              </div>
            </div>
          )}

          {isEvaluating && (
            <div className="border border-slate-100 rounded-xl p-8 bg-slate-50/50 flex flex-col items-center justify-center gap-3 text-center min-h-[300px]">
              <RefreshCw className="h-10 w-10 text-emerald-600 animate-spin" />
              <div>
                <p className="text-sm font-bold text-slate-800">Assessing response accuracy...</p>
                <p className="text-xs text-slate-500 mt-1">Checking terminology, code safety pattern alignments, and SPFx parameters.</p>
              </div>
            </div>
          )}

          {lastFeedback && !isEvaluating && (
            <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-4 animate-fade-in" id="evaluation-card">
              <div className="flex justify-between items-center pb-3 border-b border-slate-100">
                <span className="text-xs font-bold font-mono text-slate-400 uppercase">SCREENER SCORECARD</span>
                <span className={`px-2.5 py-1 text-sm font-extrabold rounded-lg ${
                  lastFeedback.score >= 80 ? "bg-emerald-100 text-emerald-800" :
                  lastFeedback.score >= 60 ? "bg-yellow-100 text-yellow-800" : "bg-rose-100 text-rose-800"
                }`}>
                  Verdict: {lastFeedback.score}%
                </span>
              </div>

              {/* Critical Keywords checklist */}
              {lastFeedback.criticalKeywords && lastFeedback.criticalKeywords.length > 0 && (
                <div className="space-y-2">
                  <span className="text-xs font-bold text-slate-400 block font-mono">EXPECTED KEYWORDS EXPECTED / ADDRESSED:</span>
                  <div className="flex flex-wrap gap-1.5" id="keyword-badges">
                    {lastFeedback.criticalKeywords.map((kw, idx) => (
                      <span
                        key={idx}
                        className="px-2 py-1 text-[10px] font-bold tracking-tight rounded-md bg-indigo-50 text-indigo-700"
                      >
                        {kw}
                      </span>
                    ))}
                  </div>
                </div>
              )}

              {/* Specific feedback text */}
              <div className="space-y-2">
                <span className="text-xs font-bold text-slate-400 block font-mono">CONSTRUCTIVE REVIEWS:</span>
                <p className="text-xs text-slate-600 leading-relaxed whitespace-pre-line">{lastFeedback.feedback}</p>
              </div>

              {/* Model optimal response panel */}
              <div className="space-y-1">
                <span className="text-xs font-bold text-slate-400 block font-mono">MODEL ANSWER FOR MEMORIZATION:</span>
                <div className="bg-slate-900 text-slate-100 p-4 rounded-xl text-xs overflow-auto max-h-64 leading-normal font-sans">
                  <div className="markdown-body">
                    <Markdown>{lastFeedback.optimalAnswer}</Markdown>
                  </div>
                </div>
              </div>

              {/* Transition control to next round */}
              <div className="pt-2 flex justify-end">
                <button
                  onClick={() => fetchNextQuestion(session.topic, false)}
                  className="flex items-center gap-1 px-5 py-2 text-xs font-bold bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg transition-all cursor-pointer"
                  id="btn-next-round-question"
                >
                  Fetch Next Question <ChevronRight className="h-4 w-4" />
                </button>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
