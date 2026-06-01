export interface QuestionHistoryItem {
  question: string;
  userAnswer: string;
  score: number;
  feedback: string;
  optimalAnswer: string;
}

export interface InterviewSession {
  topic: string;
  currentQuestion: string;
  round: number;
  history: QuestionHistoryItem[];
  isLoading: boolean;
}

export interface CodeChallenge {
  id: string;
  title: string;
  category: string;
  prompt: string;
  starterCode: string;
  expectedBehavior: string;
}

export interface CodeGradingResult {
  score: number;
  compiled: boolean;
  issues: string[];
  strengths: string[];
  optimizedCode: string;
  explanation: string;
}

export interface QuizQuestion {
  id: string;
  question: string;
  options: string[];
  correctAnswerIndex: number;
  explanation: string;
  category: string;
}

export interface Flashcard {
  id: string;
  category: string;
  front: string;
  back: string;
}

export interface TargetStack {
  role: string;
  level: string;
  coreTech: string[];
}
