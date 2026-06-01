import { useState, useEffect } from "react";
import { QuizQuestion, TargetStack } from "../types";
import { Check, X, Award, RefreshCw, HelpCircle, ChevronRight, AlertCircle } from "lucide-react";

const INITIAL_TRIVIA: Record<string, Omit<QuizQuestion, "id">[]> = {
  ".NET / C#": [
    {
      question: "Which keyword is used to ensure that a resource's memory is disposed of immediately when it goes out of scope?",
      options: [
        "using",
        "dispose",
        "finally",
        "finalize"
      ],
      correctAnswerIndex: 0,
      explanation: "The 'using' statement (dynamic syntactic sugar for a try-finally block executing IDisposable.Dispose()) guarantees that Dispose is called on the targeted object when it finishes, releasing heavy unmanaged resources (e.g. DbConnection, HTTP Client clients) immediately.",
      category: ".NET / C#"
    },
    {
      question: "What is the primary difference between a 'struct' (ValueType) and a 'class' (ReferenceType) in C#?",
      options: [
        "Structs are stored on the Stack; Classes are stored on the Heap.",
        "Struct parameters are always immutable.",
        "Classes can implement interfaces, whereas Structs cannot.",
        "Structs support multiple inheritance; Classes only support single inheritance."
      ],
      correctAnswerIndex: 0,
      explanation: "Structs are typically stored directly on the execution stack (unless captured in a heap container), meaning variables hold their real values directly. Classes are reference objects stored inside the heap, where variables only hold point-references to their target instances.",
      category: ".NET / C#"
    }
  ],
  "React": [
    {
      question: "In React, what will happen if you set state directly in the body of a functional component without any wrapper hook or callback?",
      options: [
        "It will trigger an infinite re-render loop.",
        "React will silently ignore the modification.",
        "The component will compile but crash only on mobile layouts.",
        "It will execute perfectly since React handles synchronization automatically."
      ],
      correctAnswerIndex: 0,
      explanation: "Setting state in the component render body forces a re-render. This re-render evaluates the body again, invoking the state setter once more, triggering a endless infinite render loop that locks the browser.",
      category: "React"
    }
  ],
  "SharePoint & SPFx": [
    {
      question: "Which build utility or command is used to bundle resources for an SPFx solution ready for Production distribution?",
      options: [
        "gulp bundle --ship",
        "npm run build:prod",
        "spfx bundle production",
        "gulp webpack-optimize"
      ],
      correctAnswerIndex: 0,
      explanation: "In standard SharePoint Framework (SPFx), running 'gulp bundle --ship' (or gulp bundle -p) compiles high-minification assets under the production manifest, avoiding local development references, and preparing files for packaging.",
      category: "SharePoint & SPFx"
    }
  ]
};

export default function TriviaQuiz({ targetStack }: { targetStack: TargetStack }) {
  const categories = targetStack.coreTech;
  const [selectedCategory, setSelectedCategory] = useState<string>(categories[0] || "React");
  const [questions, setQuestions] = useState<QuizQuestion[]>([]);
  const [currentQuestionIndex, setCurrentQuestionIndex] = useState(0);
  const [selectedOptionIndex, setSelectedOptionIndex] = useState<number | null>(null);
  const [isAnswerSubmitted, setIsAnswerSubmitted] = useState(false);
  const [score, setScore] = useState(0);
  const [isGenerating, setIsGenerating] = useState(false);
  const [errorStatus, setErrorStatus] = useState<string | null>(null);
  const [quizFinished, setQuizFinished] = useState(false);

  // Sync selectedCategory when the technology stack changes
  useEffect(() => {
    if (categories.length > 0) {
      setSelectedCategory(categories[0]);
    }
  }, [targetStack]);

  useEffect(() => {
    // Initialize standard mock quiz questions from defaults or build customized mock trivia on the fly
    const fallbackQuizzes = INITIAL_TRIVIA[selectedCategory] || [
      {
        question: `Which of the following is core to managing resource teardowns and async concurrency loops cleanly in ${selectedCategory}?`,
        options: [
          "Avoid releasing any open stream buffers",
          "Explicitly wrap resources inside standard try-finally, using, or with-statement context managers",
          "Hardcode sensitive keys in client source repositories",
          "Utilize nested infinite render hooks"
        ],
        correctAnswerIndex: 1,
        explanation: `Creating high-performance applications in ${selectedCategory} requires using robust resource management structures to prevent socket, database connection, or memory allocations from leaking when blocks terminate.`,
        category: selectedCategory
      },
      {
        question: `What are key benefits of working with asynchronous (async/await or non-blocking coroutines) in modern ${selectedCategory}?`,
        options: [
          "Ensures the system blocks thread operations to process single elements",
          "Allows the runtime to handle other jobs or serve network loops while waiting for slower I/O results",
          "Deletes compiler configurations on compile errors",
          "Suppresses exceptions automatically without try-catch"
        ],
        correctAnswerIndex: 1,
        explanation: `Asynchronous development is ideal for I/O operations (like querying APIs or database lists), releasing the current worker context rather than locking execution frames.`,
        category: selectedCategory
      }
    ];

    const defaults = fallbackQuizzes.map((q, i) => ({
      ...q,
      id: `${selectedCategory}-${i}`
    }));
    setQuestions(defaults);
    setCurrentQuestionIndex(0);
    setSelectedOptionIndex(null);
    setIsAnswerSubmitted(false);
    setScore(0);
    setQuizFinished(false);
    setErrorStatus(null);
  }, [selectedCategory, targetStack]);

  const loadAIQuiz = async () => {
    setIsGenerating(true);
    setErrorStatus(null);
    try {
      const response = await fetch("/api/quiz/generate", {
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
        const errData = await response.json();
        throw new Error(errData.error || "Could not retrieve quiz questions.");
      }

      const data = await response.json();
      if (data.questions && data.questions.length > 0) {
        const parsed: QuizQuestion[] = data.questions.map((q: any, i: number) => ({
          id: `gemini-quiz-${i}-${Date.now()}`,
          category: selectedCategory,
          question: q.question,
          options: q.options,
          correctAnswerIndex: q.correctAnswerIndex,
          explanation: q.explanation
        }));
        setQuestions(parsed);
        setCurrentQuestionIndex(0);
        setSelectedOptionIndex(null);
        setIsAnswerSubmitted(false);
        setScore(0);
        setQuizFinished(false);
      } else {
        throw new Error("Did not return questions.");
      }
    } catch (err: any) {
      setErrorStatus(err.message || "Failed to load custom quiz.");
    } finally {
      setIsGenerating(false);
    }
  };

  const handleOptionSelect = (index: number) => {
    if (isAnswerSubmitted) return;
    setSelectedOptionIndex(index);
  };

  const handleSubmitAnswer = () => {
    if (selectedOptionIndex === null || isAnswerSubmitted) return;
    setIsAnswerSubmitted(true);

    const question = questions[currentQuestionIndex];
    if (selectedOptionIndex === question.correctAnswerIndex) {
      setScore((prev) => prev + 1);
    }
  };

  const handleNextQuestion = () => {
    setSelectedOptionIndex(null);
    setIsAnswerSubmitted(false);

    if (currentQuestionIndex + 1 < questions.length) {
      setCurrentQuestionIndex((prev) => prev + 1);
    } else {
      setQuizFinished(true);
    }
  };

  const handleRestart = () => {
    setCurrentQuestionIndex(0);
    setSelectedOptionIndex(null);
    setIsAnswerSubmitted(false);
    setScore(0);
    setQuizFinished(false);
  };

  const currentQuestion = questions[currentQuestionIndex];

  return (
    <div className="bg-white rounded-xl shadow-xs border border-slate-100 p-6 space-y-6" id="trivia-main">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div>
          <h2 className="text-xl font-bold text-slate-900">Theoretical Knowledge Quiz</h2>
          <p className="text-sm text-slate-500">Test your reflexes on potential multiple choice interview items</p>
        </div>
        <button
          onClick={loadAIQuiz}
          disabled={isGenerating}
          className="flex items-center gap-2 px-4 py-2 text-xs font-semibold text-emerald-600 bg-emerald-50 hover:bg-emerald-100 disabled:bg-slate-100 disabled:text-slate-400 rounded-lg transition-colors cursor-pointer"
          id="btn-quiz-generate"
        >
          <RefreshCw className={`h-4 w-4 ${isGenerating ? "animate-spin" : ""}`} />
          {isGenerating ? "Creating 5 AI Questions..." : "Generate 5 AI Exam Questions"}
        </button>
      </div>

      {errorStatus && (
        <div className="p-3 bg-rose-50 border border-rose-100 text-rose-800 rounded-lg text-xs flex items-center gap-2 focus-within:ring-0">
          <AlertCircle className="h-4 w-4 shrink-0" />
          <span>{errorStatus}</span>
        </div>
      )}

      {/* Categories */}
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
            id={`quiz-cat-${cat.replace(/\s+/g, '-').replace('&', 'and')}`}
          >
            {cat}
          </button>
        ))}
      </div>

      {!quizFinished && currentQuestion ? (
        <div className="space-y-6" id="quiz-question-container">
          {/* Progress Indicator */}
          <div className="flex justify-between items-center text-xs font-semibold text-slate-500">
            <span>Question {currentQuestionIndex + 1} of {questions.length}</span>
            <span className="font-mono text-emerald-600 shrink-0">Score: {score} / {questions.length}</span>
          </div>

          <div className="p-5 bg-slate-50 border border-slate-100 rounded-xl">
            <h3 className="text-base font-bold text-slate-800 leading-relaxed">
              {currentQuestion.question}
            </h3>
          </div>

          {/* Options grid */}
          <div className="grid grid-cols-1 gap-3">
            {currentQuestion.options.map((option, idx) => {
              let optionStyle = "border-slate-200 bg-white hover:border-slate-300";
              
              if (selectedOptionIndex === idx) {
                optionStyle = "border-indigo-600 bg-indigo-50/30 text-indigo-900";
              }

              if (isAnswerSubmitted) {
                if (idx === currentQuestion.correctAnswerIndex) {
                  optionStyle = "border-emerald-500 bg-emerald-50/70 text-emerald-900 font-medium";
                } else if (selectedOptionIndex === idx) {
                  optionStyle = "border-rose-400 bg-rose-50/40 text-rose-900 line-through";
                } else {
                  optionStyle = "border-slate-100 bg-slate-50/30 text-slate-400 opacity-60";
                }
              }

              return (
                <button
                  key={idx}
                  onClick={() => handleOptionSelect(idx)}
                  disabled={isAnswerSubmitted}
                  className={`w-full text-left p-4 rounded-xl border-2 text-sm transition-all flex items-start gap-3 cursor-pointer ${optionStyle}`}
                  id={`quiz-option-${idx}`}
                >
                  <span className="w-6 h-6 rounded-full bg-slate-100 flex items-center justify-center font-bold text-xs font-mono text-slate-600 shrink-0 mt-0.5">
                    {String.fromCharCode(65 + idx)}
                  </span>
                  <span className="leading-snug">{option}</span>
                </button>
              );
            })}
          </div>

          {/* Explanation panel */}
          {isAnswerSubmitted && (
            <div className="p-4 bg-emerald-50/20 border border-emerald-100 text-slate-700 text-xs rounded-xl space-y-2 animate-fade-in" id="quiz-explanation">
              <div className="flex items-center gap-1.5 text-emerald-700 font-bold font-mono">
                <HelpCircle className="h-4 w-4" /> EXPLANATION:
              </div>
              <p className="leading-relaxed whitespace-pre-line">{currentQuestion.explanation}</p>
            </div>
          )}

          {/* Action button */}
          <div className="flex justify-end gap-3" id="quiz-action-wrapper">
            {!isAnswerSubmitted ? (
              <button
                onClick={handleSubmitAnswer}
                disabled={selectedOptionIndex === null}
                className="px-6 py-2.5 bg-slate-950 hover:bg-slate-900 text-white disabled:bg-slate-100 disabled:text-slate-400 rounded-lg text-sm font-bold transition-colors cursor-pointer"
                id="btn-quiz-submit"
              >
                Lock Answer
              </button>
            ) : (
              <button
                onClick={handleNextQuestion}
                className="flex items-center gap-2 px-6 py-2.5 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg text-sm font-bold transition-all cursor-pointer"
                id="btn-quiz-next"
              >
                {currentQuestionIndex + 1 < questions.length ? "Next Question" : "Finish Quiz"}
                <ChevronRight className="h-4 w-4" />
              </button>
            )}
          </div>
        </div>
      ) : (
        currentQuestionIndex === 0 && !isGenerating && (
          <div className="py-12 text-center text-slate-400 text-sm">
            Select a category above or click "Generate 5 AI Exam Questions".
          </div>
        )
      )}

      {quizFinished && (
        <div className="text-center py-8 space-y-5" id="quiz-finished-layout">
          <Award className="h-16 w-16 text-yellow-500 mx-auto animate-bounce" id="quiz-badge-icon" />
          <div className="space-y-2">
            <h3 className="text-xl font-bold text-slate-900">Quiz Completed!</h3>
            <p className="text-slate-500 text-sm font-medium">
              You scored <span className="text-indigo-600 font-extrabold text-lg">{score}</span> out of{" "}
              <span className="font-extrabold text-lg">{questions.length}</span> (
              {Math.round((score / questions.length) * 100)}%)
            </p>
          </div>
          <button
            onClick={handleRestart}
            className="px-6 py-2.5 bg-slate-950 hover:bg-slate-900 text-white rounded-lg text-sm font-bold transition-colors inline-block cursor-pointer"
            id="btn-quiz-restart"
          >
            Attempt Again
          </button>
        </div>
      )}
    </div>
  );
}
