import React, { useState, useRef, useMemo, useEffect } from 'react';
import type { AnalysisInput, AnalysisOutput, TemplateType } from './types';
import { analyzeQA } from './services/geminiService';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import * as pdfjs from 'pdfjs-dist';

// PDF.js 워커 설정
pdfjs.GlobalWorkerOptions.workerSrc = `https://esm.sh/pdfjs-dist@${pdfjs.version}/build/pdf.worker.mjs`;

const ErrorBanner: React.FC<{ message: string }> = ({ message }) => (
  <div className="mb-4 p-3 bg-amber-950/30 border border-amber-900/50 rounded flex items-center gap-3 animate-in fade-in slide-in-from-top-1">
    <svg className="w-4 h-4 text-amber-500 shrink-0" fill="none" stroke="currentColor" viewBox="0 0 24 24">
      <path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M12 9v2m0 4h.01m-6.938 4h13.856c1.54 0 2.502-1.667 1.732-3L13.732 4c-.77-1.333-2.694-1.333-3.464 0L3.34 16c-.77 1.333.192 3 1.732 3z" />
    </svg>
    <p className="text-[11px] font-bold text-amber-200/80 uppercase tracking-tight">{message}</p>
  </div>
);

const App: React.FC = () => {
  const [isAdmin, setIsAdmin] = useState(false);

  // Reference / Prompt는 plan 변경과 무관하게 누적 유지 (localStorage)
  const savedReference = localStorage.getItem('qa_engine_reference_data') || '';
  const savedPrompt = localStorage.getItem('qa_engine_prompt_override') || '';

  const [input, setInput] = useState<AnalysisInput>({
    project: '', phase: '', purpose: '', plan: '', qa: '', memo: '',
    request: '기획 리스크 탐색 및 질문 도출',
    referenceData: savedReference,
    templateType: 'questions',
    issueTicket: '', issueSummary: '', actualProblem: '',
    missedQuestions: '', missedChecks: '', riskReclassification: '',
    futureCriteria: '', stopPoints: ''
  });

  // ✅ 프롬프트 오버라이드 (Admin만 수정 가능)
  const [promptOverride, setPromptOverride] = useState<string>(savedPrompt);
  const [showAux, setShowAux] = useState(false);
  const [showPrompt, setShowPrompt] = useState(false);

  const [output, setOutput] = useState<AnalysisOutput | null>(null);
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [isParsingFile, setIsParsingFile] = useState(false);
  const [isDragging, setIsDragging] = useState(false);

  const fileInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    localStorage.setItem('qa_engine_reference_data', input.referenceData);
  }, [input.referenceData]);

  useEffect(() => {
    localStorage.setItem('qa_engine_prompt_override', promptOverride);
  }, [promptOverride]);

  const validationError = useMemo(() => {
    switch (input.templateType) {
      case 'questions':
      case 'summary':
      case 'failure_detection':
        if (!input.plan.trim()) return "기획서 원문 데이터가 필요합니다.";
        // NOTE: 기존 요구사항에 따르면 failure_detection은 referenceData도 필수일 수 있음.
        // TODO: 최종 요구사항 확정 후 아래 라인 활성화 권장
        // if (input.templateType === 'failure_detection' && !input.referenceData.trim()) return "실패 감지를 위해 Reference 기준 데이터가 필요합니다.";
        break;
      case 'learning':
        if (!input.actualProblem?.trim()) return "발생한 문제 데이터가 필요합니다.";
        break;
      case 'rule_extraction':
        if (!input.plan.trim()) return "변환할 텍스트가 필요합니다.";
        break;
    }
    return null;
  }, [input]);

  const handleInputChange = (field: keyof AnalysisInput, value: any) => {
    setInput((prev: AnalysisInput) => ({ ...prev, [field]: value }));
  };

  const processFile = async (file: File) => {
    setIsParsingFile(true);
    try {
      const arrayBuffer = await file.arrayBuffer();
      let extractedText = "";
      const fileName = file.name.toLowerCase();

      if (fileName.endsWith('.xlsx') || fileName.endsWith('.xls')) {
        const workbook = XLSX.read(arrayBuffer, { type: 'array' });
        workbook.SheetNames.forEach(n => {
          extractedText += `[시트: ${n}]\n${XLSX.utils.sheet_to_csv(workbook.Sheets[n])}\n\n`;
        });
      } else if (fileName.endsWith('.pptx')) {
        const zip = await JSZip.loadAsync(arrayBuffer);
        const slides = Object.keys(zip.files)
          .filter(f => f.match(/ppt\/slides\/slide(\d+)\.xml/))
          .sort((a, b) => {
            const aNum = parseInt(a.match(/slide(\d+)/)?.[1] || "0");
            const bNum = parseInt(b.match(/slide(\d+)/)?.[1] || "0");
            return aNum - bNum;
          });

        for (const s of slides) {
          const xml = await zip.files[s].async("string");
          const parser = new DOMParser();
          const doc = parser.parseFromString(xml, "text/xml");
          const nodes = doc.getElementsByTagName("a:t");
          extractedText += `[슬라이드 ${s.match(/slide(\d+)/)?.[1]}]\n`;
          for (let i = 0; i < nodes.length; i++) extractedText += (nodes[i].textContent || "") + " ";
          extractedText += "\n\n";
        }
      } else if (fileName.endsWith('.pdf')) {
        const loadingTask = pdfjs.getDocument({ data: arrayBuffer });
        const pdf = await loadingTask.promise;
        let fullText = "";
        for (let i = 1; i <= pdf.numPages; i++) {
          const page = await pdf.getPage(i);
          const textContent = await page.getTextContent();
          const pageText = (textContent.items as any[]).map((item: any) => item.str).join(" ");
          fullText += `[PDF Page ${i}]\n${pageText}\n\n`;
        }
        extractedText = fullText;
      } else {
        extractedText = new TextDecoder().decode(arrayBuffer);
      }

      handleInputChange('plan', extractedText);
      setOutput(null);
    } catch (err: any) {
      alert(`파일 처리 실패: ${err?.message || '알 수 없는 오류'}`);
    } finally {
      setIsParsingFile(false);
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  };

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) await processFile(file);
  };

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
  };

  const handleDrop = async (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      const validExtensions = ['.pptx', '.xlsx', '.xls', '.txt', '.pdf'];
      const fileName = file.name.toLowerCase();
      if (validExtensions.some(ext => fileName.endsWith(ext))) {
        await processFile(file);
      } else {
        alert('지원되지 않는 파일 형식입니다. (PPTX, XLSX, PDF, TXT만 가능)');
      }
    }
  };

  const handleExecute = async () => {
    if (validationError) return;
    setIsAnalyzing(true);
    try {
      // ✅ promptOverride를 입력으로 함께 전달
      // TODO: types.ts에 AnalysisInput에 promptOverride?: string 추가 권장
      // TODO: geminiService.analyzeQA가 promptOverride를 실제로 사용하도록 반영 필요
      const payload = { ...(input as any), promptOverride: promptOverride?.trim() || "" } as any;
      const result = await analyzeQA(payload);
      setOutput(result);
    } catch (err) {
      alert("분석 엔진 응답 실패.");
    } finally {
      setIsAnalyzing(false);
    }
  };

  const resetPromptToEmpty = () => {
    setPromptOverride("");
  };

  return (
    <div className="h-screen flex flex-col bg-zinc-950 text-zinc-300 font-sans overflow-hidden">
      {/* HEADER */}
      <header className="h-14 border-b border-zinc-800 bg-zinc-900 flex items-center justify-between px-6 shrink-0">
        <div className="flex items-center gap-6">
          <div className="flex items-center gap-3">
            <div className="w-8 h-8 bg-zinc-700 flex items-center justify-center rounded border border-zinc-600">
              <svg className="w-4 h-4 text-zinc-300" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path d="M9 12l2 2 4-4m5.618-4.016A11.955 11.955 0 0112 2.944a11.955 11.955 0 01-8.618 3.04A12.02 12.02 0 003 9c0 5.591 3.824 10.29 9 11.622 5.176-1.332 9-6.03 9-11.622 0-1.042-.133-2.052-.382-3.016z" strokeWidth="2.5"/></svg>
            </div>
            <div>
              <h1 className="text-sm font-black text-zinc-100 tracking-tight uppercase">QA ENGINE</h1>
              <p className="text-[9px] font-mono text-zinc-500 uppercase tracking-widest">Workflow Support System</p>
            </div>
          </div>

          <div className="flex items-center gap-2 px-3 py-1 bg-zinc-800/50 rounded-full border border-zinc-700">
            <span className={`text-[9px] font-black uppercase ${!isAdmin ? 'text-blue-500' : 'text-zinc-600'}`}>Basic</span>
            <button
              onClick={() => {
                setIsAdmin(!isAdmin);
                if (isAdmin) handleInputChange('templateType', 'questions');
              }}
              className={`w-8 h-4 rounded-full relative transition-colors ${isAdmin ? 'bg-blue-600' : 'bg-zinc-700'}`}
            >
              <div className={`absolute top-0.5 w-3 h-3 bg-white rounded-full transition-all ${isAdmin ? 'left-4.5' : 'left-0.5'}`} />
            </button>
            <span className={`text-[9px] font-black uppercase ${isAdmin ? 'text-blue-500' : 'text-zinc-600'}`}>Admin</span>
          </div>
        </div>

        <div className="flex items-center gap-4">
          <div className="flex bg-zinc-800 p-0.5 rounded border border-zinc-700">
            <ModeButton id="questions" label="질문 목록" current={input.templateType} onClick={handleInputChange} />
            <ModeButton id="summary" label="리스크 요약" current={input.templateType} onClick={handleInputChange} />
            <ModeButton id="failure_detection" label="실패 감지" current={input.templateType} onClick={handleInputChange} />

            {isAdmin && (
              <>
                <div className="w-px h-4 bg-zinc-700 mx-1 self-center" />
                <ModeButton id="learning" label="사후 학습" current={input.templateType} onClick={handleInputChange} />
                <ModeButton id="rule_extraction" label="규칙 추출" current={input.templateType} onClick={handleInputChange} />
              </>
            )}
          </div>

          <button
            onClick={handleExecute}
            disabled={isAnalyzing || !!validationError}
            className={`h-9 px-8 text-xs font-black rounded flex items-center gap-2 transition-all ${
              isAnalyzing || validationError ? "bg-zinc-800 text-zinc-600 cursor-not-allowed border border-zinc-700" : "bg-blue-700 hover:bg-blue-600 text-white shadow-lg active:scale-95"
            }`}
          >
            {isAnalyzing ? "분석 중..." : "분석 실행"}
          </button>
        </div>
      </header>

      <main className="flex-1 flex overflow-hidden">
        {/* LEFT PANEL */}
        <section className="w-[420px] border-r border-zinc-800 bg-zinc-950 flex flex-col shrink-0">
          <div className="flex-1 overflow-y-auto custom-scrollbar p-6 space-y-6">
            {validationError && <ErrorBanner message={validationError} />}

            <div className="space-y-4">
              <div className="flex justify-between items-center">
                <label className="text-[10px] font-black text-zinc-500 uppercase tracking-widest">01. 입력 데이터</label>
                <button onClick={() => fileInputRef.current?.click()} className="text-[9px] text-zinc-500 hover:text-white flex items-center gap-1 transition-colors">
                  <svg className="w-3 h-3" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-8l-4-4m0 0L8 8m4-4v12" strokeWidth="2"/></svg>
                  파일 업로드
                </button>
                <input type="file" ref={fileInputRef} className="hidden" onChange={handleFileUpload} accept=".pptx,.xlsx,.xls,.txt,.pdf" />
              </div>

              <div
                className={`relative group transition-all duration-300 rounded border-2 border-dashed ${isDragging ? 'border-blue-500 bg-blue-500/10' : 'border-zinc-800 hover:border-zinc-700 bg-zinc-900'}`}
                onDragOver={handleDragOver}
                onDragLeave={handleDragLeave}
                onDrop={handleDrop}
              >
                <textarea
                  className="w-full h-80 bg-transparent p-4 text-xs font-mono leading-relaxed outline-none custom-scrollbar resize-none placeholder:text-zinc-700"
                  placeholder="기획서 원문을 입력하거나 PPT/Excel/PDF 파일을 드래그하십시오..."
                  value={input.plan}
                  onChange={(e) => handleInputChange('plan', e.target.value)}
                />

                {isDragging && (
                  <div className="absolute inset-0 flex flex-col items-center justify-center bg-blue-600/20 backdrop-blur-sm pointer-events-none rounded">
                    <svg className="w-10 h-10 text-blue-400 mb-2 animate-bounce" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                      <path d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"/>
                    </svg>
                    <p className="text-xs font-black text-blue-300 uppercase tracking-widest">Drop to Parse Document</p>
                  </div>
                )}

                {isParsingFile && (
                  <div className="absolute inset-0 flex flex-col items-center justify-center bg-zinc-900/80 backdrop-blur-sm rounded">
                    <div className="w-6 h-6 border-2 border-zinc-700 border-t-zinc-300 rounded-full animate-spin mb-2"></div>
                    <p className="text-[9px] font-black text-zinc-400 uppercase tracking-widest">Parsing Structure...</p>
                  </div>
                )}
              </div>
            </div>

            {isAdmin && input.templateType === 'learning' && (
              <div className="space-y-4 pt-4 border-t border-zinc-800">
                <InputGroup label="티켓 번호" value={input.issueTicket} field="issueTicket" onChange={handleInputChange} />
                <TextAreaGroup label="실제 발생한 문제" value={input.actualProblem} field="actualProblem" onChange={handleInputChange} height="h-24" />
              </div>
            )}

            {/* 추가 맥락 */}
            <div className="border border-zinc-800 rounded bg-zinc-900/30">
              <button onClick={() => setShowAux(!showAux)} className="w-full flex justify-between items-center px-4 py-3 text-[10px] font-black text-zinc-500 uppercase hover:bg-zinc-800 transition-all">
                <span>02. 추가 맥락 (선택)</span>
                <svg className={`w-3 h-3 transition-transform ${showAux ? 'rotate-180' : ''}`} fill="none" stroke="currentColor" viewBox="0 0 24 24"><path d="M19 9l-7 7-7-7" strokeWidth="2.5"/></svg>
              </button>
              {showAux && (
                <div className="p-4 space-y-4 border-t border-zinc-800 bg-zinc-900/50">
                  <TextAreaGroup label="QA 질의응답 히스토리" value={input.qa} field="qa" onChange={handleInputChange} height="h-20" />
                  <TextAreaGroup label="QA 개인 메모" value={input.memo} field="memo" onChange={handleInputChange} height="h-20" />
                  <TextAreaGroup
                    label="Reference 기준 데이터"
                    value={input.referenceData}
                    field="referenceData"
                    onChange={handleInputChange}
                    height="h-40"
                    disabled={!isAdmin}
                    placeholder={!isAdmin ? "Reference 데이터는 Admin 모드에서만 수정할 수 있습니다." : "Reference 기준 데이터를 입력하십시오..."}
                  />
                </div>
              )}
            </div>

            {/* ✅ 프롬프트 입력 (오버라이드) */}
            <div className="border border-zinc-800 rounded bg-zinc-900/30">
              <button onClick={() => setShowPrompt(!showPrompt)} className="w-full flex justify-between items-center px-4 py-3 text-[10px] font-black text-zinc-500 uppercase hover:bg-zinc-800 transition-all">
                <span>03. 프롬프트 (선택)</span>
                <svg className={`w-3 h-3 transition-transform ${showPrompt ? 'rotate-180' : ''}`} fill="none" stroke="currentColor" viewBox="0 0 24 24"><path d="M19 9l-7 7-7-7" strokeWidth="2.5"/></svg>
              </button>

              {showPrompt && (
                <div className="p-4 space-y-3 border-t border-zinc-800 bg-zinc-900/50">
                  <div className="flex items-center justify-between">
                    <p className="text-[9px] font-black text-zinc-600 uppercase tracking-widest">Prompt Override</p>
                    <div className="flex items-center gap-2">
                      <button
                        onClick={resetPromptToEmpty}
                        disabled={!isAdmin}
                        className={`text-[9px] font-black uppercase px-2 py-1 rounded border ${
                          !isAdmin ? 'opacity-40 cursor-not-allowed border-zinc-800 text-zinc-600' : 'border-zinc-700 text-zinc-400 hover:text-white hover:border-zinc-500'
                        }`}
                        title="프롬프트를 빈 값으로 초기화"
                      >
                        Reset
                      </button>
                    </div>
                  </div>

                  <textarea
                    className={`w-full h-40 bg-zinc-900 border border-zinc-800 rounded p-2 text-xs outline-none focus:border-zinc-700 custom-scrollbar ${
                      !isAdmin ? 'opacity-60 cursor-not-allowed bg-zinc-950' : ''
                    }`}
                    value={promptOverride}
                    onChange={(e) => setPromptOverride(e.target.value)}
                    disabled={!isAdmin}
                    placeholder={!isAdmin ? "Basic 모드에서는 프롬프트를 수정할 수 없습니다. (Admin 모드에서만 편집)" : "여기에 프롬프트를 직접 입력하면, 분석 시 이 프롬프트를 우선 적용합니다."}
                  />

                  <div className="text-[10px] text-zinc-500 leading-relaxed">
                    - 입력된 프롬프트는 로컬에 저장되어 기획서를 바꿔도 유지됩니다.<br />
                    - 분석 실행 시 서비스로 <span className="font-mono text-zinc-300">promptOverride</span> 필드로 전달됩니다.
                  </div>
                </div>
              )}
            </div>

          </div>
        </section>

        {/* RIGHT PANEL */}
        <section className="flex-1 bg-zinc-950 overflow-y-auto p-12 custom-scrollbar relative">
          {!output && !isAnalyzing && (
            <div className="h-full flex flex-col items-center justify-center opacity-10 select-none">
              <p className="text-[11px] font-black tracking-[0.4em] uppercase">Engine Standby</p>
            </div>
          )}

          {isAnalyzing && (
            <div className="h-full flex flex-col items-center justify-center">
              <div className="w-12 h-12 border-4 border-zinc-800 border-t-blue-600 rounded-full animate-spin mb-6"></div>
              <p className="text-[10px] font-mono text-zinc-500 tracking-[0.4em] uppercase animate-pulse">Analyzing Logic Chain...</p>
            </div>
          )}

          {output && !isAnalyzing && (
            <div className="max-w-4xl mx-auto space-y-16 animate-in fade-in duration-500">
              {/* 질문 목록 탭 */}
              {input.templateType === 'questions' && output.questions && (
                <div className="space-y-10">
                  <div className="flex justify-between items-end border-b border-zinc-800 pb-3">
                    <h2 className="text-base font-black text-zinc-100 uppercase tracking-tight">QA 확인 질문 목록</h2>
                    <span className="text-[10px] text-zinc-600 font-mono">Total {output.questions.length} items</span>
                  </div>
                  <div className="grid gap-6">
                    {output.questions.map((q: any) => (
                      <div key={q.id} className="bg-zinc-900/80 border border-zinc-800 rounded overflow-hidden hover:border-zinc-700 transition-colors">
                        <div className="px-4 py-2 bg-zinc-800/40 flex justify-between items-center border-b border-zinc-800">
                          <span className="text-[10px] font-black text-zinc-500 font-mono uppercase tracking-tighter">{q.riskCategory}</span>
                          <span className="text-[10px] font-bold text-zinc-600">{q.id}</span>
                        </div>
                        <div className="p-5 space-y-4">
                          <p className="text-[15px] text-zinc-200 leading-relaxed font-bold whitespace-pre-wrap">{q.text}</p>

                          <div className="bg-zinc-950/50 p-3 rounded border border-zinc-800/50">
                            <span className="text-[9px] font-black text-zinc-600 uppercase block mb-1">Check Point</span>
                            <p className="text-xs text-zinc-500 italic">{q.hint}</p>
                          </div>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {/* 리스크 요약 탭 */}
              {input.templateType === 'summary' && output.riskSummary && (
                <div className="space-y-12">
                  <div className="flex justify-between items-end border-b border-zinc-800 pb-3">
                    <h2 className="text-base font-black text-zinc-100 uppercase tracking-tight">QA 리스크 요약</h2>
                  </div>

                  {/* 확정 리스크 */}
                  <div className="space-y-6">
                    <h3 className="text-xs font-black text-zinc-500 uppercase tracking-[0.2em] pl-3 border-l-2 border-zinc-600">■ 확정 리스크</h3>
                    {output.riskSummary.confirmed.map((risk: any, i: number) => (
                      <div key={i} className="bg-zinc-900 border border-zinc-800 rounded-lg p-6 hover:border-zinc-700 transition-all border-l-4 border-l-zinc-600 shadow-xl space-y-6">
                        <div className="flex justify-between items-start">
                          <p className="text-base font-black text-zinc-100 whitespace-pre-wrap flex-1 mr-4">{risk.content}</p>
                          <div className="text-[10px] font-black text-zinc-500 uppercase px-2 py-0.5 border border-zinc-800 rounded shrink-0">{risk.riskCategory}</div>
                        </div>

                        <div className="grid grid-cols-2 gap-6 pt-4 border-t border-zinc-800/50">
                          <div>
                            <span className="text-[9px] font-black text-zinc-600 uppercase block mb-1">발생 조건</span>
                            <p className="text-xs text-zinc-400">{risk.occurrenceConditions}</p>
                          </div>
                          <div>
                            <span className="text-[9px] font-black text-zinc-600 uppercase block mb-1">영향 범위</span>
                            <div className="flex flex-wrap gap-1">
                              {risk.impact.map((tag: string) => (
                                <span key={tag} className="px-1.5 py-0.5 bg-zinc-800 text-[9px] font-bold text-zinc-500 rounded uppercase border border-zinc-700">{tag}</span>
                              ))}
                            </div>
                          </div>
                        </div>
                      </div>
                    ))}
                  </div>

                  {/* 판단 보류 */}
                  {output.riskSummary.suspended.length > 0 && (
                    <div className="space-y-6">
                      <h3 className="text-xs font-black text-amber-600 uppercase tracking-[0.2em] pl-3 border-l-2 border-amber-800">■ 판단 보류 (가정만 존재하거나 정보 부족)</h3>
                      {output.riskSummary.suspended.map((s: any, i: number) => (
                        <div key={i} className="bg-amber-950/10 border border-amber-900/30 rounded-lg p-5">
                          <p className="text-sm text-amber-200/80 mb-3 font-medium">{s.reason}</p>
                          <div className="flex gap-2 items-center">
                            <span className="text-[9px] font-black text-amber-700 uppercase">필요 정보:</span>
                            <span className="text-[10px] font-bold text-amber-600">{s.requiredInfo}</span>
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              )}

              {/* 실패 감지 탭 */}
              {input.templateType === 'failure_detection' && output.failureDetection && (
                <div className="space-y-12">
                  <h2 className="text-base font-black text-rose-400 uppercase tracking-tight border-b border-zinc-800 pb-3">레퍼런스 기반 실패 감지</h2>
                  <div className="space-y-8">
                    {output.failureDetection.matchedReferences.map((m: any, i: number) => (
                      <div key={i} className="bg-rose-950/5 border border-rose-900/30 rounded-lg p-8 shadow-2xl">
                        <div className="flex justify-between items-center mb-6">
                          <h4 className="text-sm font-black text-rose-300 uppercase tracking-widest">{m.reference}</h4>
                        </div>
                        <div className="bg-zinc-900/80 p-5 rounded border border-rose-900/10 mb-6">
                          <span className="text-[9px] font-black text-rose-700 uppercase block mb-2">분석 근거</span>
                          <p className="text-sm text-zinc-300 leading-relaxed">{m.similarityReason}</p>
                        </div>
                        <div className="space-y-3">
                          <span className="text-[9px] font-black text-rose-500 uppercase">우선 확인 질문</span>
                          {m.priorityQuestions.map((q: string, idx: number) => (
                            <div key={idx} className="bg-zinc-950 p-4 rounded border border-rose-900/20 text-xs text-zinc-200 font-bold border-l-2 border-rose-600">
                              Q. {q}
                            </div>
                          ))}
                        </div>
                      </div>
                    ))}
                    {output.failureDetection.matchedReferences.length === 0 && (
                      <div className="text-center py-20 opacity-20">
                        <p className="text-xs uppercase tracking-[0.5em]">No matching failures detected</p>
                      </div>
                    )}
                  </div>
                </div>
              )}

              {/* 관리자: 사후 학습 */}
              {isAdmin && input.templateType === 'learning' && output.learningData && (
                <div className="space-y-8">
                  <h2 className="text-base font-black text-indigo-400 uppercase tracking-tight border-b border-zinc-800 pb-3">사후 이슈 분석 결과</h2>
                  <div className="grid grid-cols-2 gap-6">
                    <div className="bg-zinc-900/50 p-6 rounded border border-zinc-800">
                      <h4 className="text-[10px] font-black text-zinc-600 uppercase mb-4">근본 원인</h4>
                      <p className="text-sm text-zinc-300">{(output as any).learningData?.rootCause}</p>
                    </div>
                    <div className="bg-zinc-900/50 p-6 rounded border border-zinc-800">
                      <h4 className="text-[10px] font-black text-zinc-600 uppercase mb-4">리스크 재분류</h4>
                      <p className="text-sm text-zinc-300">{(output as any).learningData?.reclassification}</p>
                    </div>
                  </div>
                </div>
              )}

              {/* 관리자: 규칙 추출 */}
              {isAdmin && input.templateType === 'rule_extraction' && (output as any).referenceConcept && (
                <div className="space-y-8">
                  <h2 className="text-base font-black text-emerald-400 uppercase tracking-tight border-b border-zinc-800 pb-3">Reference 개념 정제 결과</h2>
                  <div className="bg-zinc-900 p-8 rounded-lg border border-emerald-900/30">
                    <div className="mb-6">
                      <h3 className="text-xl font-black text-zinc-100">{(output as any).referenceConcept?.title}</h3>
                      <p className="text-xs text-zinc-500 font-mono mt-1">{(output as any).referenceConcept?.type}</p>
                    </div>
                    <p className="text-sm text-zinc-400 leading-relaxed mb-6">{(output as any).referenceConcept?.description}</p>
                    <div className="bg-zinc-950 p-5 rounded border border-zinc-800 mb-6">
                      <span className="text-[9px] font-black text-zinc-600 uppercase block mb-2">Canonical Question</span>
                      <p className="text-base font-bold text-zinc-200">Q. {(output as any).referenceConcept?.canonical_question}</p>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      {((output as any).referenceConcept?.keywords || []).map((k: string) => (
                        <span key={k} className="px-2 py-1 bg-zinc-800 border border-zinc-700 rounded text-[10px] text-zinc-500">#{k}</span>
                      ))}
                    </div>
                  </div>
                </div>
              )}

            </div>
          )}
        </section>
      </main>

      <footer className="h-8 border-t border-zinc-800 bg-zinc-900 flex items-center justify-between px-6 shrink-0 text-[9px] font-mono text-zinc-600 tracking-widest uppercase">
        <div className="flex items-center gap-2">
          <div className="w-1 h-1 bg-blue-500 rounded-full animate-pulse"></div>
          <span>&copy; 2025 QA ENGINE SYSTEM // ALL DATA IS TEMPORARY</span>
        </div>
      </footer>
    </div>
  );
};

const ModeButton = ({ id, label, current, onClick }: { id: TemplateType, label: string, current: TemplateType, onClick: any }) => (
  <button
    onClick={() => onClick('templateType', id)}
    className={`px-3 py-1 text-[10px] font-black rounded transition-all uppercase tracking-tight ${
      current === id ? "bg-zinc-600 text-white shadow-inner" : "text-zinc-500 hover:text-zinc-300"
    }`}
  >
    {label}
  </button>
);

const InputGroup = ({ label, value, field, onChange }: any) => (
  <div className="space-y-1">
    <label className="text-[9px] text-zinc-500 font-black uppercase tracking-widest">{label}</label>
    <input
      type="text"
      className="w-full bg-zinc-900 border border-zinc-800 rounded p-2 text-xs outline-none focus:border-zinc-700"
      value={value}
      onChange={(e) => onChange(field, e.target.value)}
    />
  </div>
);

const TextAreaGroup = ({ label, value, field, onChange, height, disabled, placeholder }: any) => (
  <div className="space-y-1">
    <label className="text-[9px] text-zinc-500 font-black uppercase tracking-widest">{label}</label>
    <textarea
      className={`w-full ${height} bg-zinc-900 border border-zinc-800 rounded p-2 text-xs outline-none focus:border-zinc-700 custom-scrollbar ${
        disabled ? 'opacity-50 cursor-not-allowed bg-zinc-950' : ''
      }`}
      value={value}
      onChange={(e) => onChange(field, e.target.value)}
      disabled={disabled}
      placeholder={placeholder}
    />
  </div>
);

export default App;
