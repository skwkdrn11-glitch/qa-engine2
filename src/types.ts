// src/types.ts
// NOTE: App.tsx / geminiService.ts가 실제로 사용하는 필드명에 맞춘 최소 타입 정의

export type TemplateType =
  | "questions"
  | "summary"
  | "failure_detection"
  | "learning"
  | "rule_extraction";

export interface AnalysisInput {
  // 화면/로직에서 쓰는 모드 값
  templateType: TemplateType;

  // 요청(무엇을 뽑고 싶은지)
  request: string;

  // 기본 입력들
  project: string;
  phase: string;
  purpose: string;

  // 기획서 원문
  plan: string;

  // QA 기록/메모
  qa: string;
  memo: string;

  // failure_detection에서 쓰는 reference 기준
  referenceData: string;

  // learning에서 쓰는 입력
  issueTicket?: string;
  issueSummary?: string;
  actualProblem?: string;
  // QA 누락/리스크 재분류(learning 등에서 활용)
  missedQuestions?: string;
  missedChecks?: string;
  riskReclassification?: string;

  futureCriteria?: string;
  stopPoints?: string;

}

// output은 화면에서 쓰는 키만 최소로 정의하고, 세부 구조는 느슨하게 둔다(초보 단계 빌드 안정 목적)
export interface AnalysisOutput {
  // questions 모드
  questions?: any;

  // summary 모드
  riskSummary?: any;

  // failure_detection 모드
  failureDetection?: any;

  // learning 모드
  learningData?: any;

  // 기타 공통/디버그용
  raw?: any;
}
