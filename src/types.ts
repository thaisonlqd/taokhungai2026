export interface InputData {
  text: string;
  files: File[];
}

export interface QuestionConfig {
  count: number;
  difficulty: "easy" | "medium" | "hard";
  type: "multiple-choice" | "essay" | "true-false";
}

export interface AppStep {
  id: number;
  title: string;
  description: string;
}

export interface GenerationState {
  isGenerating: boolean;
  progress: number;
  error: string | null;
}

export interface Lesson {
  id: string;
  title: string;
  content: string;
}

export interface Chapter {
  id: string;
  title: string;
  lessons: Lesson[];
}

export interface LevelConfig {
  level: number;
  description: string;
}

declare global {
  interface Window {
    aistudio?: {
      openSelectKey?: () => Promise<void>;
      hasSelectedApiKey?: () => Promise<boolean>;
    };
  }
}
