import { GoogleGenAI } from "@google/genai";
import type { AnalysisInput, AnalysisOutput } from "../types";

export const analyzeQA = async (input: AnalysisInput): Promise<AnalysisOutput> => {
  const ai = new GoogleGenAI({ apiKey: import.meta.env.VITE_API_KEY });

  const promptOverride = (input as any)?.promptOverride?.trim?.() || "";

  let systemInstruction = "";
  let userPrompt = "";

  if (["questions", "summary", "failure_detection"].includes(input.templateType)) {
    const defaultSystemInstruction = `당신은 QA 엔지니어의 판단을 보조하는 분석 모델이다.
아래 입력은 QA가 실제 검토 과정에서 작성한 원본 데이터이며,
당신의 역할은 이를 종합 분석하여
1) QA 확인 질문 목록
2) QA 리스크 요약
3) 기존 레퍼런스 기준 기반 실패 감지
를 수행하는 것이다.

[절대 규칙]
1) 출력은 반드시 JSON 하나만 반환한다. 설명 문장, 마크다운, 주석을 포함하지 마라.
2) 사실(FACT)과 가정(ASSUMPTION)을 엄격히 구분한다.
   - FACT: 기획서/메모에서 확인 가능한 명시적 사실.
   - ASSUMPTION: 확인되지 않은 추론 또는 가정.
3) **가정만 존재하는 항목은 반드시 suspended(판단 보류)로 분리하라.**
4) 질문은 검증 가능한 형태여야 하며, 리스크 요약은 질문형 문장을 포함하지 않는다.
5) riskCategory는 반드시 아래 6개 중 하나만 사용한다:
   ["진행차단","흐름저해","결과오인","조건부","회피가능","성취무효화"]

[출력 문자열 포맷 규칙]
- questions[].text 필드는 반드시 아래 형식을 따른다:
  "질문 본문\\nFACT: [확인된 사실]\\nASSUMPTION: [추론된 가정]"
- riskSummary.confirmed[].content 필드는 반드시 아래 형식을 따른다:
  "리스크 내용\\nFACT: [근거 사실]\\nASSUMPTION: [발생 시나리오 가정]\\nIMPACT: [영향 범위 요약]"

[분석 지침]
■ 질문 목록 생성: 최대 20개, 검증 가능한 단문 형태.
■ 리스크 요약 생성: 이미 판단 가능한 리스크만 요약. 확정 불가한 항목은 판단 보류로 분리.
■ 실패 감지: 레퍼런스 존재 시 기획서와 충돌/유사 지점 분석.`;

    systemInstruction = promptOverride || defaultSystemInstruction;

    userPrompt = `다음 입력을 분석하여 JSON으로 출력하라.

0.1 기획서(plan):
"""${input.plan}"""

0.2 추가 맥락:
- 질의 응답 기록(qaHistory): """${input.qa}"""
- QA 개인 메모(qaMemo): """${input.memo}"""

0.3 레퍼런스(reference):
"""${input.referenceData}"""

OUTPUT JSON SCHEMA:
{
  "questions": [
    {
      "id": "Q01",
      "text": "질문 본문\\nFACT: ...\\nASSUMPTION: ...",
      "riskCategory": "진행차단|흐름저해|결과오인|조건부|회피가능|성취무효화",
      "hint": "검증 시 확인해야 할 포인트",
      "confidence": 0.0
    }
  ],
  "riskSummary": {
    "confirmed": [
      {
        "content": "리스크 내용\\nFACT: ...\\nASSUMPTION: ...\\nIMPACT: 플레이/과금/라이브/관측",
        "riskCategory": "진행차단|...",
        "occurrenceConditions": "발생 조건",
        "impact": ["플레이","과금","라이브","관측"]
      }
    ],
    "suspended": [
      {
        "reason": "판단 불가 사유 또는 순수 가정만 존재하는 리스크",
        "requiredInfo": "추가로 필요한 정보(기획/개발/로그)"
      }
    ]
  },
  "failureDetection": {
    "matchedReferences": [
      {
        "reference": "레퍼런스 요약",
        "similarityReason": "유사 또는 충돌 판단 근거",
        "priorityQuestions": ["우선 확인해야 할 질문"]
      }
    ]
  }
}`;
  } else if (input.templateType === "rule_extraction") {
    const defaultSystemInstruction = `QA 기준 정제기. 선택된 항목을 Reference 개념으로 변환하여 JSON으로 출력하라.`;
    systemInstruction = promptOverride || defaultSystemInstruction;

    userPrompt = `INPUT: { "text": "${input.plan.substring(0, 1000)}", "context": "${input.memo}" }
OUTPUT JSON SCHEMA: { "referenceConcept": { ... } }`;
  } else if (input.templateType === "learning") {
    const defaultSystemInstruction = `사후 이슈 분석기. 사실과 원인을 분석하여 JSON으로 출력하라.`;
    systemInstruction = promptOverride || defaultSystemInstruction;

    userPrompt = `INPUT: { "ticket": "${input.issueTicket}", "problem": "${input.actualProblem}" }
OUTPUT JSON SCHEMA: { "learningData": { ... } }`;
  }

  const response = await ai.models.generateContent({
    model: "gemini-3-pro-preview",
    contents: userPrompt,
    config: {
      systemInstruction,
      responseMimeType: "application/json",
    },
  });

  return JSON.parse(response.text || "{}");
};
