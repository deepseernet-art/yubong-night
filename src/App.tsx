import React, { useState, useRef, useCallback } from 'react';
import { UploadCloud, FileSpreadsheet, FileText, File as FileIcon, Loader2, CheckCircle2, XCircle, AlertCircle, RefreshCw, Edit2, Save, Trash2 } from 'lucide-react';
import { GoogleGenAI, Type } from '@google/genai';
import * as XLSX from 'xlsx';
import { Document, Packer, Paragraph, Table, TableCell, TableRow, TextRun, WidthType, BorderStyle, AlignmentType } from 'docx';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';

function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

interface Student {
  id: string;
  grade: string;
  class: string;
  number: string;
  name: string;
  ate: boolean;
}

const fileToBase64 = (file: File): Promise<string> => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.readAsDataURL(file);
    reader.onload = () => resolve(reader.result as string);
    reader.onerror = (error) => reject(error);
  });
};

export default function App() {
  const [files, setFiles] = useState<File[]>([]);
  const [previewUrls, setPreviewUrls] = useState<string[]>([]);
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [analyzingProgress, setAnalyzingProgress] = useState<{current: number, total: number} | null>(null);
  const [students, setStudents] = useState<Student[]>([]);
  const [error, setError] = useState<string | null>(null);
  const [filter, setFilter] = useState<'all' | 'ate' | 'not_ate'>('all');
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editForm, setEditForm] = useState<Partial<Student>>({});
  
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      processFiles(Array.from(e.target.files));
    }
  };

  const handleDrop = useCallback((e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      processFiles(Array.from(e.dataTransfer.files));
    }
  }, []);

  const processFiles = (selectedFiles: File[]) => {
    setError(null);
    
    const validFiles = selectedFiles.filter(f => f.type.startsWith('image/'));
    if (validFiles.length === 0) {
      setError('이미지 파일만 업로드 가능합니다. (JPG, PNG 등)');
      return;
    }
    
    if (validFiles.length > 10) {
      setError('최대 10장의 이미지만 한 번에 업로드할 수 있습니다.');
      return;
    }

    const oversized = validFiles.find(f => f.size > 10 * 1024 * 1024);
    if (oversized) {
      setError('파일 용량이 너무 큽니다. 각 이미지는 10MB 이하여야 합니다.');
      return;
    }

    setFiles(validFiles);
    setPreviewUrls(validFiles.map(f => URL.createObjectURL(f)));
    analyzeImages(validFiles);
  };

  const analyzeImages = async (imageFiles: File[]) => {
    setIsAnalyzing(true);
    setError(null);
    setStudents([]);
    let allStudents: Student[] = [];

    try {
      const ai = new GoogleGenAI({ apiKey: (import.meta as any).env.VITE_GEMINI_API_KEY || process.env.GEMINI_API_KEY || '' });
      
      for (let i = 0; i < imageFiles.length; i++) {
        // Add a small delay between files to avoid hitting rate limits too quickly
        if (i > 0) {
          await new Promise(resolve => setTimeout(resolve, 1000));
        }

        setAnalyzingProgress({ current: i + 1, total: imageFiles.length });
        const imageFile = imageFiles[i];
        const base64Data = await fileToBase64(imageFile);
        const mimeType = imageFile.type;
        
        const response = await ai.models.generateContent({
          model: 'gemini-3-flash-preview',
          contents: {
            parts: [
              {
                inlineData: {
                  data: base64Data.split(',')[1],
                  mimeType,
                },
              },
              {
                text: "이미지는 A4 가로 또는 세로 방향이며 2단으로 구성되어 있습니다. 왼쪽 단을 위에서 아래로 먼저 읽고, 그 다음 오른쪽 단을 위에서 아래로 읽으세요. 각 행은[학년, 반, 번호, 이름, 체크란]으로 구성되어 있습니다. 체크란에 동그라미(O)나 브이(v) 표시가 있으면 'ate': true, 비어있거나 X표시 등 다른 표시가 있으면 'ate': false로 판단하여 JSON 배열 형태로 반환하세요.",
              },
            ],
          },
          config: {
            responseMimeType: "application/json",
            responseSchema: {
              type: Type.ARRAY,
              items: {
                type: Type.OBJECT,
                properties: {
                  grade: { type: Type.STRING, description: "학년" },
                  class: { type: Type.STRING, description: "반" },
                  number: { type: Type.STRING, description: "번호" },
                  name: { type: Type.STRING, description: "이름" },
                  ate: { type: Type.BOOLEAN, description: "석식 여부 (O, v 표시는 true, 빈칸이나 X는 false)" }
                },
                required: ["grade", "class", "number", "name", "ate"]
              }
            }
          }
        });

        const resultText = response.text || '[]';
        const parsedData = JSON.parse(resultText);
        
        const studentsWithIds = parsedData.map((s: any) => ({
          ...s,
          id: Math.random().toString(36).substr(2, 9)
        }));
        
        allStudents = [...allStudents, ...studentsWithIds];
      }
      setStudents(allStudents);
    } catch (err: any) {
      console.error("Analysis error:", err);
      
      let errorMessage = '이미지 분석 중 오류가 발생했습니다.';
      const errorStr = JSON.stringify(err);
      
      if (err.message?.includes('429') || err.message?.includes('RESOURCE_EXHAUSTED') || errorStr.includes('429') || errorStr.includes('RESOURCE_EXHAUSTED')) {
        errorMessage = 'API 사용량이 초과되었습니다. 잠시 후 다시 시도해 주세요. (무료 버전은 분당 요청 횟수가 제한되어 있습니다.)';
      } else if (err.message) {
        errorMessage += ` (${err.message})`;
      }
      
      setError(errorMessage);
    } finally {
      setIsAnalyzing(false);
      setAnalyzingProgress(null);
    }
  };

  const handleRetry = () => {
    if (files.length > 0) {
      analyzeImages(files);
    }
  };

  const handleEditClick = (student: Student) => {
    setEditingId(student.id);
    setEditForm(student);
  };

  const handleSaveEdit = () => {
    if (editingId) {
      setStudents(students.map(s => s.id === editingId ? { ...s, ...editForm } as Student : s));
      setEditingId(null);
      setEditForm({});
    }
  };

  const handleCancelEdit = () => {
    setEditingId(null);
    setEditForm({});
  };

  const handleDelete = (id: string) => {
    if (window.confirm('이 학생의 데이터를 삭제하시겠습니까?')) {
      setStudents(students.filter(s => s.id !== id));
    }
  };

  const filteredStudents = students.filter(s => {
    if (filter === 'ate') return s.ate;
    if (filter === 'not_ate') return !s.ate;
    return true;
  });

  const stats = {
    total: students.length,
    ate: students.filter(s => s.ate).length,
    notAte: students.filter(s => !s.ate).length,
  };

  // Helper to get sorted and formatted students for export
  const getExportData = () => {
    return [...students].sort((a, b) => {
      const gA = parseInt(a.grade) || 0;
      const gB = parseInt(b.grade) || 0;
      if (gA !== gB) return gA - gB;
      
      const cA = parseInt(a.class) || 0;
      const cB = parseInt(b.class) || 0;
      if (cA !== cB) return cA - cB;
      
      const nA = parseInt(a.number) || 0;
      const nB = parseInt(b.number) || 0;
      return nA - nB;
    }).map(s => ({
      ...s,
      number: s.number.padStart(2, '0')
    }));
  };

  // Export Functions
  const exportToExcel = () => {
    const exportData = getExportData();
    const today = new Date().toISOString().split('T')[0];
    const worksheet = XLSX.utils.json_to_sheet(
      exportData.map((s, index) => ({
        '일련번호': index + 1,
        '학년': s.grade,
        '반': s.class,
        '번호': s.number,
        '이름': s.name,
        '석식여부': s.ate ? 'O' : 'X',
        '분석일': today
      }))
    );
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "석식참석명단");
    XLSX.writeFile(workbook, `석식참석명단_${today}.xlsx`);
  };

  const createWordTable = (studentsList: any[]) => {
    const today = new Date().toISOString().split('T')[0];
    return new Table({
      rows: [
        new TableRow({
          children: ['일련번호', '학년', '반', '번호', '이름', '석식여부', '분석일'].map(text => 
            new TableCell({
              children: [new Paragraph({ children: [new TextRun({ text, bold: true })], alignment: AlignmentType.CENTER })],
              shading: { fill: "F3F4F6" },
              margins: { top: 100, bottom: 100, left: 100, right: 100 }
            })
          ),
        }),
        ...studentsList.map((s, index) => 
          new TableRow({
            children: [(index + 1).toString(), s.grade, s.class, s.number, s.name, s.ate ? 'O' : 'X', today].map(text => 
              new TableCell({
                children: [new Paragraph({ children: [new TextRun({ text })], alignment: AlignmentType.CENTER })],
                margins: { top: 100, bottom: 100, left: 100, right: 100 }
              })
            ),
          })
        )
      ],
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: {
        top: { style: BorderStyle.SINGLE, size: 1, color: "000000" },
        bottom: { style: BorderStyle.SINGLE, size: 1, color: "000000" },
        left: { style: BorderStyle.SINGLE, size: 1, color: "000000" },
        right: { style: BorderStyle.SINGLE, size: 1, color: "000000" },
        insideHorizontal: { style: BorderStyle.SINGLE, size: 1, color: "000000" },
        insideVertical: { style: BorderStyle.SINGLE, size: 1, color: "000000" },
      }
    });
  };

  const exportToWord = async () => {
    const exportData = getExportData();
    const today = new Date().toISOString().split('T')[0];
    const currentStats = {
      total: students.length,
      ate: students.filter(s => s.ate).length,
      notAte: students.filter(s => !s.ate).length,
    };

    const doc = new Document({
      sections: [{
        properties: {},
        children: [
          new Paragraph({ 
            children: [new TextRun({ text: `석식 참석 명단_${today}`, bold: true, size: 32 })], 
            alignment: AlignmentType.CENTER, 
            spacing: { after: 400 } 
          }),
          new Paragraph({ 
            children: [
              new TextRun({ text: `전체 인원: ${currentStats.total}명 | `, size: 24 }),
              new TextRun({ text: `참석 인원: ${currentStats.ate}명 | `, size: 24, color: "059669" }),
              new TextRun({ text: `불참 인원: ${currentStats.notAte}명`, size: 24, color: "E11D48" })
            ],
            alignment: AlignmentType.CENTER,
            spacing: { after: 400 }
          }),
          createWordTable(exportData)
        ],
      }],
    });

    const blob = await Packer.toBlob(doc);
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `석식참석명단_${today}.docx`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const exportToHWP = () => {
    const exportData = getExportData();
    const today = new Date().toISOString().split('T')[0];
    const currentStats = {
      total: students.length,
      ate: students.filter(s => s.ate).length,
      notAte: students.filter(s => !s.ate).length,
    };

    const tableHtml = `
      <table style="width: 100%; border-collapse: collapse; text-align: center; font-family: 'Malgun Gothic', sans-serif; margin-top: 20px; font-size: 10pt;">
        <thead>
          <tr>
            <th style="border: 1px solid black; padding: 10px 5px; background-color: #f3f4f6; width: 10%;">일련번호</th>
            <th style="border: 1px solid black; padding: 10px 5px; background-color: #f3f4f6; width: 10%;">학년</th>
            <th style="border: 1px solid black; padding: 10px 5px; background-color: #f3f4f6; width: 10%;">반</th>
            <th style="border: 1px solid black; padding: 10px 5px; background-color: #f3f4f6; width: 10%;">번호</th>
            <th style="border: 1px solid black; padding: 10px 5px; background-color: #f3f4f6; width: 25%;">이름</th>
            <th style="border: 1px solid black; padding: 10px 5px; background-color: #f3f4f6; width: 15%;">석식여부</th>
            <th style="border: 1px solid black; padding: 10px 5px; background-color: #f3f4f6; width: 20%;">분석일</th>
          </tr>
        </thead>
        <tbody>
          ${exportData.map((s, index) => `
            <tr>
              <td style="border: 1px solid black; padding: 8px 5px;">${index + 1}</td>
              <td style="border: 1px solid black; padding: 8px 5px;">${s.grade}</td>
              <td style="border: 1px solid black; padding: 8px 5px;">${s.class}</td>
              <td style="border: 1px solid black; padding: 8px 5px;">${s.number}</td>
              <td style="border: 1px solid black; padding: 8px 5px;">${s.name}</td>
              <td style="border: 1px solid black; padding: 8px 5px;">${s.ate ? 'O' : 'X'}</td>
              <td style="border: 1px solid black; padding: 8px 5px;">${today}</td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    `;

    const htmlContent = `
      <!DOCTYPE html>
      <html>
      <head>
        <meta charset="utf-8">
        <title>석식 참석 명단_${today}</title>
        <style>
          @page { size: A4; margin: 20mm; }
          body { font-family: 'Malgun Gothic', sans-serif; line-height: 1.6; }
        </style>
      </head>
      <body>
        <h2 style="text-align: center; font-size: 22pt; margin-bottom: 10px;">석식 참석 명단_${today}</h2>
        <p style="text-align: center; font-size: 12pt; color: #444; margin-bottom: 30px;">
          전체 인원: ${currentStats.total}명 | 
          <span style="color: #059669; font-weight: bold;">참석 인원: ${currentStats.ate}명</span> | 
          <span style="color: #E11D48; font-weight: bold;">불참 인원: ${currentStats.notAte}명</span>
        </p>
        ${tableHtml}
      </body>
      </html>
    `;

    const blob = new Blob([htmlContent], { type: 'application/vnd.hwp' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `석식참석명단_${today}.hwp`;
    a.click();
    URL.revokeObjectURL(url);
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans p-6">
      <div className="max-w-5xl mx-auto space-y-8">
        
        {/* Header */}
        <header className="text-center space-y-2">
          <h1 className="text-3xl font-bold tracking-tight text-slate-900">석식 참석 명단 분석기</h1>
          <p className="text-slate-500">종이 명단을 촬영하여 업로드하면 자동으로 데이터를 추출해 엑셀, 워드, 한글 파일로 변환합니다.</p>
        </header>

        {/* Upload Area */}
        {!students.length && !isAnalyzing && (
          <div className="space-y-8">
            <div 
              className="border-2 border-dashed border-slate-300 rounded-2xl p-12 text-center bg-white hover:bg-slate-50 transition-colors cursor-pointer"
              onDragOver={(e) => e.preventDefault()}
              onDrop={handleDrop}
              onClick={() => fileInputRef.current?.click()}
            >
              <input 
                type="file" 
                ref={fileInputRef} 
                className="hidden" 
                accept="image/*"
                multiple
                onChange={handleFileChange}
              />
              <div className="mx-auto w-16 h-16 bg-indigo-50 text-indigo-600 rounded-full flex items-center justify-center mb-4">
                <UploadCloud size={32} />
              </div>
              <h3 className="text-lg font-semibold mb-2">클릭하거나 이미지를 드래그하여 업로드 (최대 10장)</h3>
              <p className="text-sm text-slate-500">A4 가로/세로형 명단 사진 (JPG, PNG 등, 각 최대 10MB)</p>
            </div>

            {/* Usage Guide */}
            <div className="bg-white border border-slate-200 rounded-2xl p-8 shadow-sm space-y-6">
              <h2 className="text-xl font-bold flex items-center gap-2">
                <AlertCircle className="text-indigo-600" size={24} />
                웹 앱 사용 방법
              </h2>
              <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                <div className="space-y-2">
                  <div className="w-8 h-8 bg-indigo-600 text-white rounded-full flex items-center justify-center font-bold">1</div>
                  <h4 className="font-semibold">명단 촬영 및 업로드</h4>
                  <p className="text-sm text-slate-500">종이 석식 명단을 선명하게 촬영하세요. 체크 표시가 잘 보이도록 찍는 것이 중요합니다. 여러 장을 한 번에 올릴 수 있습니다.</p>
                </div>
                <div className="space-y-2">
                  <div className="w-8 h-8 bg-indigo-600 text-white rounded-full flex items-center justify-center font-bold">2</div>
                  <h4 className="font-semibold">AI 분석 및 데이터 확인</h4>
                  <p className="text-sm text-slate-500">AI가 이미지에서 학년, 반, 번호, 이름, 체크 여부를 자동으로 추출합니다. 분석이 끝나면 표에서 내용을 확인하고 수정할 수 있습니다.</p>
                </div>
                <div className="space-y-2">
                  <div className="w-8 h-8 bg-indigo-600 text-white rounded-full flex items-center justify-center font-bold">3</div>
                  <h4 className="font-semibold">파일 내보내기</h4>
                  <p className="text-sm text-slate-500">데이터가 정확하다면 원하는 형식(Excel, Word, HWP)의 버튼을 눌러 다운로드하세요. 파일명에 오늘 날짜가 자동으로 포함됩니다.</p>
                </div>
              </div>
              <div className="bg-slate-50 p-4 rounded-xl text-xs text-slate-500 leading-relaxed">
                <p>• 팁: 조명이 밝은 곳에서 수평을 맞춰 촬영하면 인식률이 더 높아집니다.</p>
                <p>• 개인정보 보호: 업로드된 이미지는 분석 후 즉시 삭제되며 서버에 저장되지 않습니다.</p>
              </div>
            </div>
          </div>
        )}

        {/* Error State */}
        {error && (
          <div className="bg-red-50 border border-red-200 text-red-700 p-4 rounded-xl flex items-start gap-3">
            <AlertCircle className="shrink-0 mt-0.5" size={20} />
            <div className="flex-1">
              <h4 className="font-semibold">오류 발생</h4>
              <p className="text-sm mt-1">{error}</p>
            </div>
            <button 
              onClick={handleRetry}
              className="flex items-center gap-1 text-sm font-medium bg-red-100 hover:bg-red-200 px-3 py-1.5 rounded-lg transition-colors"
            >
              <RefreshCw size={14} /> 재시도
            </button>
          </div>
        )}

        {/* Loading State */}
        {isAnalyzing && (
          <div className="bg-white border border-slate-200 rounded-2xl p-12 text-center shadow-sm">
            <div className="flex justify-center gap-3 mb-6 flex-wrap">
              {previewUrls.slice(0, 3).map((url, idx) => (
                <div key={idx} className="relative w-24 h-24">
                  <img src={url} alt={`Preview ${idx + 1}`} className="w-full h-full object-cover rounded-xl opacity-50" />
                  {idx === 0 && (
                    <div className="absolute inset-0 flex items-center justify-center">
                      <Loader2 className="animate-spin text-indigo-600" size={40} />
                    </div>
                  )}
                </div>
              ))}
              {previewUrls.length > 3 && (
                <div className="w-24 h-24 bg-slate-100 rounded-xl flex items-center justify-center text-slate-500 font-medium">
                  +{previewUrls.length - 3}
                </div>
              )}
            </div>
            <h3 className="text-xl font-semibold mb-2">
              이미지를 분석하고 있습니다... {analyzingProgress ? `(${analyzingProgress.current}/${analyzingProgress.total})` : ''}
            </h3>
            <p className="text-slate-500">AI가 명단의 체크 표시를 확인하여 데이터를 추출 중입니다. 잠시만 기다려주세요.</p>
          </div>
        )}

        {/* Results Area */}
        {students.length > 0 && !isAnalyzing && (
          <div className="space-y-6">
            
            {/* Stats & Filters */}
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 bg-white p-4 rounded-2xl border border-slate-200 shadow-sm">
              <div className="flex gap-4">
                <div className="text-center px-4 py-2 bg-slate-50 rounded-xl">
                  <div className="text-xs text-slate-500 font-medium uppercase tracking-wider mb-1">총 인원</div>
                  <div className="text-2xl font-bold text-slate-900">{stats.total}명</div>
                </div>
                <div className="text-center px-4 py-2 bg-emerald-50 rounded-xl">
                  <div className="text-xs text-emerald-600 font-medium uppercase tracking-wider mb-1">급식</div>
                  <div className="text-2xl font-bold text-emerald-700">{stats.ate}명</div>
                </div>
                <div className="text-center px-4 py-2 bg-rose-50 rounded-xl">
                  <div className="text-xs text-rose-600 font-medium uppercase tracking-wider mb-1">미급식</div>
                  <div className="text-2xl font-bold text-rose-700">{stats.notAte}명</div>
                </div>
              </div>

              <div className="flex bg-slate-100 p-1 rounded-xl">
                <button
                  onClick={() => setFilter('all')}
                  className={cn("px-4 py-2 rounded-lg text-sm font-medium transition-colors", filter === 'all' ? "bg-white text-slate-900 shadow-sm" : "text-slate-500 hover:text-slate-700")}
                >
                  전체보기
                </button>
                <button
                  onClick={() => setFilter('ate')}
                  className={cn("px-4 py-2 rounded-lg text-sm font-medium transition-colors", filter === 'ate' ? "bg-white text-emerald-600 shadow-sm" : "text-slate-500 hover:text-slate-700")}
                >
                  급식
                </button>
                <button
                  onClick={() => setFilter('not_ate')}
                  className={cn("px-4 py-2 rounded-lg text-sm font-medium transition-colors", filter === 'not_ate' ? "bg-white text-rose-600 shadow-sm" : "text-slate-500 hover:text-slate-700")}
                >
                  미급식
                </button>
              </div>
            </div>

            {/* Data Table */}
            <div className="bg-white border border-slate-200 rounded-2xl shadow-sm overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left text-sm">
                  <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 font-medium">
                    <tr>
                      <th className="px-6 py-4 text-slate-500 font-medium">일련번호</th>
                      <th className="px-6 py-4 text-slate-500 font-medium">학년</th>
                      <th className="px-6 py-4 text-slate-500 font-medium">반</th>
                      <th className="px-6 py-4 text-slate-500 font-medium">번호</th>
                      <th className="px-6 py-4 text-slate-500 font-medium">이름</th>
                      <th className="px-6 py-4 text-center text-slate-500 font-medium">급식여부</th>
                      <th className="px-6 py-4 text-right text-slate-500 font-medium">관리</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredStudents.map((student, index) => (
                      <tr key={student.id} className="hover:bg-slate-50/50 transition-colors">
                        {editingId === student.id ? (
                          <>
                            <td className="px-6 py-3 text-slate-400">{index + 1}</td>
                            <td className="px-6 py-3">
                              <input type="text" className="w-16 px-2 py-1 border rounded-md" value={editForm.grade || ''} onChange={e => setEditForm({...editForm, grade: e.target.value})} />
                            </td>
                            <td className="px-6 py-3">
                              <input type="text" className="w-16 px-2 py-1 border rounded-md" value={editForm.class || ''} onChange={e => setEditForm({...editForm, class: e.target.value})} />
                            </td>
                            <td className="px-6 py-3">
                              <input type="text" className="w-16 px-2 py-1 border rounded-md" value={editForm.number || ''} onChange={e => setEditForm({...editForm, number: e.target.value})} />
                            </td>
                            <td className="px-6 py-3">
                              <input type="text" className="w-32 px-2 py-1 border rounded-md" value={editForm.name || ''} onChange={e => setEditForm({...editForm, name: e.target.value})} />
                            </td>
                            <td className="px-6 py-3 text-center">
                              <input type="checkbox" className="w-5 h-5 rounded border-slate-300 text-indigo-600 focus:ring-indigo-600" checked={editForm.ate || false} onChange={e => setEditForm({...editForm, ate: e.target.checked})} />
                            </td>
                            <td className="px-6 py-3 text-right">
                              <div className="flex items-center justify-end gap-2">
                                <button onClick={handleSaveEdit} className="p-1.5 text-emerald-600 hover:bg-emerald-50 rounded-md" title="저장">
                                  <Save size={16} />
                                </button>
                                <button onClick={handleCancelEdit} className="p-1.5 text-slate-400 hover:bg-slate-100 rounded-md" title="취소">
                                  <XCircle size={16} />
                                </button>
                              </div>
                            </td>
                          </>
                        ) : (
                          <>
                            <td className="px-6 py-4 text-slate-400">{index + 1}</td>
                            <td className="px-6 py-4 text-slate-600">{student.grade}</td>
                            <td className="px-6 py-4 text-slate-600">{student.class}</td>
                            <td className="px-6 py-4 text-slate-600">{student.number}</td>
                            <td className="px-6 py-4 font-medium text-slate-900">{student.name}</td>
                            <td className="px-6 py-4 text-center">
                              {student.ate ? (
                                <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-xs font-medium bg-emerald-100 text-emerald-700">
                                  <CheckCircle2 size={14} /> 급식
                                </span>
                              ) : (
                                <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-xs font-medium bg-rose-100 text-rose-700">
                                  <XCircle size={14} /> 미급식
                                </span>
                              )}
                            </td>
                            <td className="px-6 py-4 text-right">
                              <div className="flex items-center justify-end gap-2">
                                <button onClick={() => handleEditClick(student)} className="p-1.5 text-slate-400 hover:text-indigo-600 hover:bg-indigo-50 rounded-md transition-colors" title="수정">
                                  <Edit2 size={16} />
                                </button>
                                <button onClick={() => handleDelete(student.id)} className="p-1.5 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-md transition-colors" title="삭제">
                                  <Trash2 size={16} />
                                </button>
                              </div>
                            </td>
                          </>
                        )}
                      </tr>
                    ))}
                    {filteredStudents.length === 0 && (
                      <tr>
                        <td colSpan={7} className="px-6 py-12 text-center text-slate-500">
                          해당하는 학생이 없습니다.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Export Actions */}
            <div className="flex flex-wrap items-center justify-center gap-4 pt-4">
              <button
                onClick={exportToExcel}
                className="flex items-center gap-2 px-6 py-3 bg-[#107C41] hover:bg-[#0B5C30] text-white font-medium rounded-xl shadow-sm transition-colors"
              >
                <FileSpreadsheet size={20} />
                Excel 내보내기
              </button>
              <button
                onClick={exportToWord}
                className="flex items-center gap-2 px-6 py-3 bg-[#2B579A] hover:bg-[#1E3E6E] text-white font-medium rounded-xl shadow-sm transition-colors"
              >
                <FileText size={20} />
                Word 내보내기
              </button>
              <button
                onClick={exportToHWP}
                className="flex items-center gap-2 px-6 py-3 bg-[#00A3E0] hover:bg-[#0082B3] text-white font-medium rounded-xl shadow-sm transition-colors"
              >
                <FileIcon size={20} />
                HWP 내보내기
              </button>
            </div>
            
            <div className="text-center">
              <button 
                onClick={() => {
                  setStudents([]);
                  setFiles([]);
                  setPreviewUrls([]);
                }}
                className="text-sm text-slate-500 hover:text-slate-700 underline underline-offset-4"
              >
                새로운 이미지 업로드하기
              </button>
            </div>

          </div>
        )}

      </div>
    </div>
  );
}

