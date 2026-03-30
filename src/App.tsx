/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { GoogleGenAI, Type } from "@google/genai";
import { 
  FileText, 
  Upload, 
  Table as TableIcon, 
  CheckCircle2, 
  AlertCircle, 
  Loader2, 
  Download,
  BookOpen,
  Cpu,
  ChevronRight,
  X,
  File as FileIcon,
  Plus,
  FileDown
} from "lucide-react";
import { motion, AnimatePresence } from "motion/react";
import { useState, useRef, ChangeEvent } from "react";
import * as mammoth from "mammoth";
import { Document, Packer, Paragraph, Table, TableCell, TableRow, WidthType, AlignmentType, HeadingLevel, TextRun, VerticalAlign } from "docx";
import { saveAs } from "file-saver";
import { jsPDF } from "jspdf";
import html2canvas from "html2canvas";

// --- Types ---
interface IntegrationRow {
  chuDe: string;
  tenBaiHoc: string;
  mucTieuBaiHoc: string;
  mucTieuTichHop: string;
  yccdTtheoKhung3439: string;
  goiYHoatDong: string;
}

interface IntegrationResult {
  khoi: string;
  mon: string;
  data: IntegrationRow[];
}

interface FileState {
  files: { file: File; selected: boolean }[];
  status: 'idle' | 'success' | 'error';
}

// --- Constants ---
const MODELS = [
  { id: "gemini-3.1-pro-preview", name: "Gemini 3.1 Pro (Mạnh nhất, chậm hơn)" },
  { id: "gemini-3-flash-preview", name: "Gemini 3 Flash (Nhanh, cân bằng)" },
  { id: "gemini-3.1-flash-lite-preview", name: "Gemini 3.1 Flash Lite (Nhanh nhất, nhẹ)" },
];

export default function App() {
  const [selectedModel, setSelectedModel] = useState(MODELS[0].id);
  const [hasApiKey, setHasApiKey] = useState(false);
  const [sgkFileState, setSgkFileState] = useState<FileState>({ files: [], status: 'idle' });
  const [khungFileState, setKhungFileState] = useState<FileState>({ files: [], status: 'idle' });
  const [sampleFileState, setSampleFileState] = useState<FileState>({ files: [], status: 'idle' });
  const [isProcessing, setIsProcessing] = useState(false);
  const [results, setResults] = useState<IntegrationRow[]>([]);
  const [metadata, setMetadata] = useState<{ khoi: string; mon: string }>({ khoi: "", mon: "" });
  const [error, setError] = useState<string | null>(null);
  const resultsRef = useRef<HTMLDivElement>(null);

  const sgkInputRef = useRef<HTMLInputElement>(null);
  const khungInputRef = useRef<HTMLInputElement>(null);
  const sampleInputRef = useRef<HTMLInputElement>(null);

  const handleFileChange = (e: ChangeEvent<HTMLInputElement>, type: 'sgk' | 'khung' | 'sample') => {
    const newFiles = Array.from(e.target.files || []).map(f => ({ file: f, selected: true }));
    if (newFiles.length > 0) {
      if (type === 'sgk') {
        setSgkFileState(prev => ({ files: [...prev.files, ...newFiles], status: 'success' }));
      } else if (type === 'khung') {
        setKhungFileState(prev => ({ files: [...prev.files, ...newFiles], status: 'success' }));
      } else {
        setSampleFileState(prev => ({ files: [...prev.files, ...newFiles], status: 'success' }));
      }
    }
    e.target.value = '';
  };

  const toggleFileSelection = (index: number, type: 'sgk' | 'khung' | 'sample') => {
    const setter = type === 'sgk' ? setSgkFileState : type === 'khung' ? setKhungFileState : setSampleFileState;
    setter(prev => ({
      ...prev,
      files: prev.files.map((f, i) => i === index ? { ...f, selected: !f.selected } : f)
    }));
  };

  const removeFile = (index: number, type: 'sgk' | 'khung' | 'sample') => {
    if (type === 'sgk') {
      setSgkFileState(prev => {
        const newFiles = prev.files.filter((_, i) => i !== index);
        return { files: newFiles, status: newFiles.length > 0 ? 'success' : 'idle' };
      });
    } else if (type === 'khung') {
      setKhungFileState(prev => {
        const newFiles = prev.files.filter((_, i) => i !== index);
        return { files: newFiles, status: newFiles.length > 0 ? 'success' : 'idle' };
      });
    } else {
      setSampleFileState(prev => {
        const newFiles = prev.files.filter((_, i) => i !== index);
        return { files: newFiles, status: newFiles.length > 0 ? 'success' : 'idle' };
      });
    }
  };

  const processFile = async (file: File): Promise<any> => {
    if (file.type === "application/pdf") {
      const base64 = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.readAsDataURL(file);
        reader.onload = () => resolve((reader.result as string).split(',')[1]);
        reader.onerror = reject;
      });
      return { inlineData: { data: base64, mimeType: "application/pdf" } };
    } else if (file.name.endsWith(".docx") || file.type === "application/vnd.openxmlformats-officedocument.wordprocessingml.document") {
      const arrayBuffer = await file.arrayBuffer();
      const result = await mammoth.extractRawText({ arrayBuffer });
      return { text: `Nội dung từ tệp ${file.name}:\n${result.value}` };
    } else {
      const text = await file.text();
      return { text: `Nội dung từ tệp ${file.name}:\n${text}` };
    }
  };

  const generateIntegration = async () => {
    const selectedSgk = sgkFileState.files.filter(f => f.selected);
    const selectedKhung = khungFileState.files.filter(f => f.selected);

    if (selectedSgk.length === 0 || selectedKhung.length === 0) {
      setError("Vui lòng chọn ít nhất một tệp SGK và một tệp Khung 3439 để tích hợp.");
      return;
    }

    setIsProcessing(true);
    setError(null);

    try {
      // Check for API key if using a model that might require it
      if (typeof window !== 'undefined' && (window as any).aistudio) {
        const hasKey = await (window as any).aistudio.hasSelectedApiKey();
        if (!hasKey) {
          await (window as any).aistudio.openSelectKey();
          // After opening, we proceed assuming the user will select a key or it's already handled
        }
      }

      // Create a new instance right before use to get the latest key
      const apiKey = process.env.API_KEY || process.env.GEMINI_API_KEY || "";
      const ai = new GoogleGenAI({ apiKey });
      
      const sgkParts = await Promise.all(selectedSgk.map(f => processFile(f.file)));
      const khungParts = await Promise.all(selectedKhung.map(f => processFile(f.file)));
      const sampleParts = await Promise.all(sampleFileState.files.filter(f => f.selected).map(f => processFile(f.file)));

      const prompt = `
        BẮT BUỘC thực hiện các bước sau một cách nghiêm ngặt:
        1. Phân tích các tệp "Sách giáo khoa (SGK)" để xác định chính xác Tên môn học và Khối lớp.
        2. DUYỆT QUA TẤT CẢ CÁC BÀI HỌC có trong tệp "SGK" đã tải lên. KHÔNG ĐƯỢC BỎ SÓT bất kỳ bài học nào.
        3. Với MỖI BÀI HỌC tìm thấy, bạn phải tìm ít nhất một Yêu cầu cần đạt (YCCĐ) phù hợp trong tệp "Khung nội dung 3439" (tương ứng với Khối lớp đã xác định) có khả năng tích hợp nội dung Trí tuệ nhân tạo vào bài học đó.
        
        QUY TẮC NGUỒN DỮ LIỆU:
        - Các cột "Chủ đề", "Tên bài học", "Mục tiêu bài học", "Mục tiêu tích hợp", "YCCĐ 3439" BẮT BUỘC phải được lấy dữ liệu từ các file nguồn (SGK và Khung 3439) mà người dùng gửi lên. Không được tự ý thêm thắt dữ liệu ngoài.
        - Cột "Gợi ý các hoạt động" (goiYHoatDong) dựa trên bài học Tin học trong SGK, có điều chỉnh để tích hợp nội dung AI theo mục tiêu mới đảm bảo theo quy định bắt buộc:
          + Hoạt động phải bám sát: Cột "Mục tiêu tích hợp" và Phù hợp với mức độ nhận thức của "Mục tiêu bài học".
          + Chỉ rõ vị trí hoặc hoạt động cụ thể trong bài học cần tích hợp năng lực số AI (Hoạt động 1, 2, 3, 4, Luyện tập, Vận dụng...). KHÔNG NHẤT THIẾT phải là Hoạt động 1 mới tích hợp AI được.
          + Mỗi hoạt động phải có ví dụ minh hoạ chi tiết, rõ ràng, thực tế.
          + Nếu bài học có nhiều hoạt động có thể tích hợp AI, hãy liệt kê TẤT CẢ chúng để người dùng có nhiều lựa chọn tham khảo. Hoạt động nào không thể tích hợp được AI thì bỏ qua.
          + ĐỊNH DẠNG ĐẦU RA BẮT BUỘC (lặp lại cho mỗi hoạt động), giữ đúng xuống dòng để phân biệt các nội dung:
            - Hoạt động <Số thứ tự>: <Tên hoạt động>
            - Mục tiêu: <Mô tả mục tiêu cụ thể của hoạt động, có tích hợp AI>
            - Ví dụ: <Ví dụ minh hoạ chi tiết, rõ ràng, gắn với nội dung bài học và AI>
            - Công cụ hỗ trợ: <Liệt kê đầy đủ các công cụ sử dụng: phần mềm, nền tảng AI, thiết bị…>
 
        QUAN TRỌNG VỀ TÀI LIỆU MẪU:
        - Nếu người dùng tải lên tệp "Khung AI(mẫu)", hãy phân tích kỹ cấu trúc, cách trình bày, ngôn ngữ và độ chi tiết của các hoạt động trong đó. Bạn PHẢI điền nội dung mới vào ĐÚNG MẪU này, không được làm sai lệch cấu trúc của mẫu.
        - Nếu KHÔNG có tệp mẫu, hãy bám sát các hướng dẫn dưới đây để tạo ra khung tích hợp AI.
        
        Trình bày kết quả dưới dạng JSON object có cấu trúc sau:
        - khoi: Khối lớp đã xác định (ví dụ: "6").
        - mon: Tên môn học đã xác định (ví dụ: "Tin học").
        - data: Một mảng các đối tượng, mỗi đối tượng gồm:
          - chuDe: Chủ đề của bài học.
          - tenBaiHoc: Tên bài học cụ thể trong SGK.
          - mucTieuBaiHoc: YCCĐ gốc của bài học đó (nội dung sau cụm từ "sau bài học này em sẽ:" hoặc tương đương).
          - mucTieuTichHop: Nội dung tích hợp một cách hài hòa giữa mục tiêu bài học gốc và YCCĐ AI tìm được trong Khung 3439.
          - yccdTtheoKhung3439: Nội dung chi tiết của YCCĐ AI tìm được trong Khung 3439 (bao gồm cả mã chỉ số và nội dung văn bản). Ví dụ: "6.C2.a. Trình bày được khái niệm cơ bản về AI".
          - goiYHoatDong: Gợi ý các hoạt động dựa trên bài học trong SGK, có điều chỉnh để tích hợp nội dung AI theo mục tiêu mới đảm bảo theo quy định bắt buộc.
        
        YÊU CẦU CHI TIẾT CHO CỘT "Gợi ý các hoạt động":
        1. Hoạt động phải bám sát cột "Mục tiêu tích hợp".
        2. Phù hợp với mức độ nhận thức của "Mục tiêu bài học".
        3. Chỉ rõ vị trí hoặc hoạt động cụ thể trong bài học cần tích hợp năng lực số AI.
        4. Mỗi hoạt động phải có ví dụ minh hoạ chi tiết, rõ ràng, thực tế.
        
        ĐỊNH DẠNG ĐẦU RA BẮT BUỘC (lặp lại cho mỗi hoạt động):
        - Hoạt động <Số thứ tự>: <Tên hoạt động>
        - Mục tiêu: <Mô tả mục tiêu cụ thể của hoạt động, có tích hợp AI>
        - Ví dụ: <Ví dụ minh hoạ chi tiết, rõ ràng, gắn với nội dung bài học và AI>
        - Công cụ hỗ trợ: <Liệt kê đầy đủ các công cụ sử dụng: phần mềm, nền tảng AI, thiết bị…>
        
        LƯU Ý QUAN TRỌNG: 
        1. Giữ đúng xuống dòng để phân biệt các nội dung Hoạt động/Mục tiêu/Ví dụ/Công cụ hỗ trợ.
        2. Không gộp dòng, không sử dụng markdown đậm/nghiêng trong nội dung cột này.
        3. Nội dung phải bám sát chương trình của môn học và Khung 3439.
      `;

      const response = await ai.models.generateContent({
        model: selectedModel,
        contents: [
          {
            parts: [
              { text: prompt },
              { text: "--- DỮ LIỆU SÁCH GIÁO KHOA ---" },
              ...sgkParts,
              { text: "--- DỮ LIỆU KHUNG 3439 ---" },
              ...khungParts,
              { text: "--- TÀI LIỆU MẪU THAM KHẢO ---" },
              ...sampleParts
            ]
          }
        ],
        config: {
          responseMimeType: "application/json",
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              khoi: { type: Type.STRING },
              mon: { type: Type.STRING },
              data: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    chuDe: { type: Type.STRING },
                    tenBaiHoc: { type: Type.STRING },
                    mucTieuBaiHoc: { type: Type.STRING },
                    mucTieuTichHop: { type: Type.STRING },
                    yccdTtheoKhung3439: { type: Type.STRING },
                    goiYHoatDong: { type: Type.STRING }
                  },
                  required: ["chuDe", "tenBaiHoc", "mucTieuBaiHoc", "mucTieuTichHop", "yccdTtheoKhung3439", "goiYHoatDong"]
                }
              }
            },
            required: ["khoi", "mon", "data"]
          }
        }
      });

      const result: IntegrationResult = JSON.parse(response.text || "{}");
      setResults(result.data || []);
      setMetadata({ khoi: result.khoi || "6", mon: result.mon || "Tin học" });
    } catch (err: any) {
      console.error(err);
      if (err.message?.includes("Requested entity was not found")) {
        setError("Lỗi API Key. Vui lòng chọn lại API Key hợp lệ.");
        if (typeof window !== 'undefined' && (window as any).aistudio) {
          await (window as any).aistudio.openSelectKey();
        }
      } else {
        setError("Có lỗi xảy ra trong quá trình xử lý. Vui lòng thử lại.");
      }
    } finally {
      setIsProcessing(false);
    }
  };

  const generateDocx = async () => {
    if (results.length === 0) return;

    const doc = new Document({
      sections: [
        {
          properties: {},
          children: [
            new Paragraph({
              children: [
                new TextRun({
                  text: `KHUNG NỘI DUNG TÍCH HỢP GIÁO DỤC TRÍ TUỆ NHÂN TẠO`,
                  bold: true,
                  size: 28,
                }),
              ],
              alignment: AlignmentType.CENTER,
              spacing: { after: 200 },
            }),
            new Paragraph({
              children: [
                new TextRun({
                  text: `Môn: ${metadata.mon} - Khối: ${metadata.khoi}`,
                  italics: true,
                  size: 24,
                }),
              ],
              alignment: AlignmentType.CENTER,
              spacing: { after: 400 },
            }),
            new Table({
              width: {
                size: 100,
                type: WidthType.PERCENTAGE,
              },
              rows: [
                new TableRow({
                  tableHeader: true,
                  children: [
                    "Chủ đề",
                    "Tên bài học",
                    "Mục tiêu bài học",
                    "Mục tiêu tích hợp",
                    "YCCĐ 3439",
                    "Gợi ý các hoạt động",
                  ].map(
                    (header) =>
                      new TableCell({
                        children: [
                          new Paragraph({
                            children: [new TextRun({ text: header, bold: true, color: "FFFFFF", size: 20 })],
                            alignment: AlignmentType.CENTER,
                          }),
                        ],
                        shading: { fill: "4F46E5" },
                        verticalAlign: VerticalAlign.CENTER,
                        margins: { top: 100, bottom: 100, left: 100, right: 100 },
                      })
                  ),
                }),
                ...results.map(
                  (row) =>
                    new TableRow({
                      children: [
                        row.chuDe,
                        row.tenBaiHoc,
                        row.mucTieuBaiHoc,
                        row.mucTieuTichHop,
                        row.yccdTtheoKhung3439,
                        row.goiYHoatDong,
                      ].map(
                        (text) =>
                          new TableCell({
                            children: text.split("\n").map(
                              (line) =>
                                new Paragraph({
                                  children: [new TextRun({ text: line, size: 18 })],
                                  spacing: { line: 240, after: 100 },
                                })
                            ),
                            verticalAlign: VerticalAlign.TOP,
                            margins: { top: 120, bottom: 120, left: 120, right: 120 },
                          })
                      ),
                    })
                ),
              ],
            }),
          ],
        },
      ],
    });

    const blob = await Packer.toBlob(doc);
    saveAs(blob, `Khung_AI_${metadata.khoi}_${metadata.mon}.docx`);
  };

  const FileList = ({ files, onRemove, onToggle, type }: { files: { file: File; selected: boolean }[], onRemove: (i: number, t: 'sgk' | 'khung' | 'sample') => void, onToggle: (i: number, t: 'sgk' | 'khung' | 'sample') => void, type: 'sgk' | 'khung' | 'sample' }) => (
    <div className="mt-2 space-y-2 w-full" onClick={(e) => e.stopPropagation()}>
      {files.map((item, i) => (
        <div key={i} className={`flex items-center justify-between p-2 rounded-lg border transition-all group ${item.selected ? 'bg-white/80 border-indigo-100 shadow-sm' : 'bg-slate-50/50 border-slate-100 opacity-60'}`}>
          <div className="flex items-center gap-2 min-w-0 flex-1 cursor-pointer" onClick={(e) => { e.stopPropagation(); onToggle(i, type); }}>
            <input 
              type="checkbox" 
              checked={item.selected} 
              readOnly
              className="w-3 h-3 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500 cursor-pointer"
            />
            <FileIcon className={`w-3 h-3 shrink-0 ${item.selected ? 'text-indigo-500' : 'text-slate-400'}`} />
            <span className={`text-[11px] font-medium truncate ${item.selected ? 'text-slate-700' : 'text-slate-400'}`}>{item.file.name}</span>
          </div>
          <button 
            onClick={(e) => { e.stopPropagation(); onRemove(i, type); }}
            className="p-1 hover:bg-rose-100 hover:text-rose-600 rounded text-slate-400 transition-colors ml-2"
          >
            <X className="w-3 h-3" />
          </button>
        </div>
      ))}
    </div>
  );

  return (
    <div className="min-h-screen bg-[#F8FAFC] text-slate-900 font-sans selection:bg-indigo-100">
      {/* Header */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-20">
        <div className="max-w-7xl mx-auto px-4 py-6 flex flex-col items-center justify-center text-center gap-3">
          <div className="flex items-center gap-4">
            <div className="w-12 h-12 bg-indigo-600 rounded-2xl flex items-center justify-center shadow-xl shadow-indigo-100 transform -rotate-3 hover:rotate-0 transition-transform duration-300">
              <Cpu className="text-white w-7 h-7" />
            </div>
            <h1 className="font-extrabold text-2xl lg:text-3xl tracking-tight text-slate-900 uppercase">
              CÔNG CỤ HỖ TRỢ TẠO KHUNG TÍCH HỢP AI
            </h1>
          </div>
          <div className="flex flex-col items-center gap-2">
            <p className="text-sm text-slate-500 font-semibold uppercase tracking-[0.2em]">
              Thiết kế bởi thầy Thái Sơn - Zalo/Mobi: 0905543215
            </p>
            <div className="flex items-center gap-2">
              <span className="h-px w-8 bg-slate-200" />
              <span className="text-[10px] font-mono bg-indigo-50 text-indigo-600 px-2 py-0.5 rounded-full border border-indigo-100">v1.2.0</span>
              <span className="h-px w-8 bg-slate-200" />
            </div>
          </div>
        </div>
      </header>

      <main className="max-w-[1600px] mx-auto px-4 py-8 space-y-8">
        {/* Top Section: Upload Controls */}
        <section className="bg-white rounded-2xl p-8 shadow-sm border border-slate-200">
          <div className="flex flex-col items-center justify-center mb-10 gap-4">
            <h2 className="text-xs font-black text-slate-500 uppercase tracking-[0.2em] flex items-center gap-2 bg-slate-100 px-6 py-2 rounded-full border border-slate-200">
              <Upload className="w-4 h-4" /> Tải lên tài liệu tích hợp
            </h2>
            
            <div className="flex flex-wrap items-center justify-center gap-4 w-full max-w-4xl">
              <div className="flex flex-col gap-1 flex-1 min-w-[250px]">
                <label className="text-[10px] font-bold text-slate-400 uppercase ml-2">Chọn mô hình Gemini</label>
                <select 
                  value={selectedModel}
                  onChange={(e) => setSelectedModel(e.target.value)}
                  className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-medium focus:ring-2 focus:ring-indigo-500 outline-none transition-all"
                >
                  {MODELS.map(m => (
                    <option key={m.id} value={m.id}>{m.name}</option>
                  ))}
                </select>
              </div>

              <div className="flex flex-col gap-1">
                <label className="text-[10px] font-bold text-slate-400 uppercase ml-2">API Key (Tùy chọn)</label>
                <button
                  onClick={async () => {
                    if (typeof window !== 'undefined' && (window as any).aistudio) {
                      await (window as any).aistudio.openSelectKey();
                    }
                  }}
                  className="flex items-center gap-2 px-4 py-3 bg-white border border-slate-200 rounded-xl text-sm font-bold text-slate-700 hover:bg-slate-50 transition-all shadow-sm active:scale-95"
                >
                  <Cpu className="w-4 h-4 text-indigo-600" />
                  Cấu hình API Key
                </button>
              </div>
            </div>
          </div>
          
          <div className="grid md:grid-cols-3 gap-8">
            {/* SGK Upload */}
            <div className="space-y-3">
              <div className="flex items-center justify-center">
                <label className="text-[11px] font-black text-indigo-600 uppercase tracking-wider text-center whitespace-nowrap">Bước 1: Sách giáo khoa SGK(Bắt buộc)</label>
              </div>
              <div 
                onClick={() => sgkInputRef.current?.click()}
                className={`group relative border-2 border-dashed rounded-2xl p-6 transition-all cursor-pointer flex flex-col items-center justify-center gap-3 h-full min-h-[200px]
                  ${sgkFileState.status === 'success' ? 'border-indigo-200 bg-indigo-50/30' : 'border-slate-200 hover:border-indigo-400 hover:bg-slate-50'}`}
              >
                <input 
                  type="file" 
                  ref={sgkInputRef} 
                  className="hidden" 
                  accept=".pdf,.docx" 
                  multiple
                  onChange={(e) => handleFileChange(e, 'sgk')} 
                />
                <div className={`w-12 h-12 rounded-full flex items-center justify-center transition-transform group-hover:scale-110 ${sgkFileState.status === 'success' ? 'bg-indigo-600 text-white' : 'bg-slate-100 text-slate-400 group-hover:text-indigo-500'}`}>
                  <BookOpen className="w-6 h-6" />
                </div>
                <div className="text-center">
                  <p className="text-sm font-black text-slate-700 mb-1">Tải lên SGK (PDF, Word)</p>
                  <p className="text-[10px] text-slate-400">Kéo thả hoặc nhấp để chọn tệp</p>
                </div>
                
                <button 
                  onClick={(e) => { e.stopPropagation(); sgkInputRef.current?.click(); }}
                  className="mt-2 flex items-center gap-2 text-xs font-bold text-white bg-indigo-600 hover:bg-indigo-700 px-4 py-2 rounded-xl shadow-md shadow-indigo-100 transition-all active:scale-95"
                >
                  <Plus className="w-4 h-4" /> Thêm tài liệu
                </button>

                <FileList files={sgkFileState.files} onRemove={removeFile} onToggle={toggleFileSelection} type="sgk" />
              </div>
            </div>

            {/* Khung 3439 Upload */}
            <div className="space-y-3">
              <div className="flex items-center justify-center">
                <label className="text-[11px] font-black text-emerald-600 uppercase tracking-wider text-center whitespace-nowrap">Bước 2: Khung nội dung 3439(Bắt buộc)</label>
              </div>
              <div 
                onClick={() => khungInputRef.current?.click()}
                className={`group relative border-2 border-dashed rounded-2xl p-6 transition-all cursor-pointer flex flex-col items-center justify-center gap-3 h-full min-h-[200px]
                  ${khungFileState.status === 'success' ? 'border-emerald-200 bg-emerald-50/30' : 'border-slate-200 hover:border-indigo-400 hover:bg-slate-50'}`}
              >
                <input 
                  type="file" 
                  ref={khungInputRef} 
                  className="hidden" 
                  accept=".pdf,.docx" 
                  multiple
                  onChange={(e) => handleFileChange(e, 'khung')} 
                />
                <div className={`w-12 h-12 rounded-full flex items-center justify-center transition-transform group-hover:scale-110 ${khungFileState.status === 'success' ? 'bg-emerald-600 text-white' : 'bg-slate-100 text-slate-400 group-hover:text-indigo-500'}`}>
                  <FileText className="w-6 h-6" />
                </div>
                <div className="text-center">
                  <p className="text-sm font-black text-slate-700 mb-1">Tải lên Khung AI 3439</p>
                  <p className="text-[10px] text-slate-400">Kéo thả hoặc nhấp để chọn tệp</p>
                </div>

                <button 
                  onClick={(e) => { e.stopPropagation(); khungInputRef.current?.click(); }}
                  className="mt-2 flex items-center gap-2 text-xs font-bold text-white bg-emerald-600 hover:bg-emerald-700 px-4 py-2 rounded-xl shadow-md shadow-emerald-100 transition-all active:scale-95"
                >
                  <Plus className="w-4 h-4" /> Thêm tài liệu
                </button>

                <FileList files={khungFileState.files} onRemove={removeFile} onToggle={toggleFileSelection} type="khung" />
              </div>
            </div>

            {/* Sample Upload */}
            <div className="space-y-3">
              <div className="flex items-center justify-center">
                <label className="text-[11px] font-black text-amber-600 uppercase tracking-wider text-center whitespace-nowrap">Bước 3: Tải lên Khung AI mẫu(không bắt buộc)</label>
              </div>
              <div 
                onClick={() => sampleInputRef.current?.click()}
                className={`group relative border-2 border-dashed rounded-2xl p-6 transition-all cursor-pointer flex flex-col items-center justify-center gap-3 h-full min-h-[200px]
                  ${sampleFileState.status === 'success' ? 'border-amber-200 bg-amber-50/30' : 'border-slate-200 hover:border-indigo-400 hover:bg-slate-50'}`}
              >
                <input 
                  type="file" 
                  ref={sampleInputRef} 
                  className="hidden" 
                  accept=".pdf,.docx" 
                  multiple
                  onChange={(e) => handleFileChange(e, 'sample')} 
                />
                <div className={`w-12 h-12 rounded-full flex items-center justify-center transition-transform group-hover:scale-110 ${sampleFileState.status === 'success' ? 'bg-amber-600 text-white' : 'bg-slate-100 text-slate-400 group-hover:text-indigo-500'}`}>
                  <CheckCircle2 className="w-6 h-6" />
                </div>
                <div className="text-center">
                  <p className="text-sm font-black text-slate-700 mb-1">Tải lên Khung AI(mẫu)</p>
                  <p className="text-[10px] text-slate-400">Kéo thả hoặc nhấp để chọn tệp</p>
                </div>

                <button 
                  onClick={(e) => { e.stopPropagation(); sampleInputRef.current?.click(); }}
                  className="mt-2 flex items-center gap-2 text-xs font-bold text-white bg-amber-600 hover:bg-amber-700 px-4 py-2 rounded-xl shadow-md shadow-amber-100 transition-all active:scale-95"
                >
                  <Plus className="w-4 h-4" /> Thêm tài liệu
                </button>

                <FileList files={sampleFileState.files} onRemove={removeFile} onToggle={toggleFileSelection} type="sample" />
              </div>
            </div>
          </div>

          <div className="mt-8 flex flex-col items-center gap-4">
            <button
              onClick={generateIntegration}
              disabled={isProcessing || sgkFileState.files.filter(f => f.selected).length === 0 || khungFileState.files.filter(f => f.selected).length === 0}
              className={`w-full max-w-md py-4 rounded-2xl font-bold text-base transition-all flex items-center justify-center gap-3 shadow-xl
                ${isProcessing || sgkFileState.files.filter(f => f.selected).length === 0 || khungFileState.files.filter(f => f.selected).length === 0
                  ? 'bg-slate-100 text-slate-400 cursor-not-allowed shadow-none' 
                  : 'bg-gradient-to-r from-indigo-600 to-violet-600 text-white hover:shadow-indigo-200 hover:-translate-y-0.5 active:scale-[0.98]'}`}
            >
              {isProcessing ? (
                <>
                  <Loader2 className="w-4 h-4 animate-spin" />
                  Đang phân tích...
                </>
              ) : (
                <>
                  Xử lý tích hợp
                  <ChevronRight className="w-4 h-4" />
                </>
              )}
            </button>

            {error && (
              <motion.div 
                initial={{ opacity: 0, y: 10 }}
                animate={{ opacity: 1, y: 0 }}
                className="p-3 bg-rose-50 border border-rose-100 rounded-lg flex items-start gap-2 text-rose-600 text-xs font-medium"
              >
                <AlertCircle className="w-4 h-4 shrink-0" />
                {error}
              </motion.div>
            )}
          </div>
        </section>

        {/* Main Content: Table Results */}
        <div className="w-full">
            <AnimatePresence mode="wait">
              {results.length > 0 ? (
                <motion.div
                  initial={{ opacity: 0 }}
                  animate={{ opacity: 1 }}
                  exit={{ opacity: 0 }}
                  className="space-y-6"
                >
                  <div className="flex items-center justify-between">
                    <div>
                      <h2 className="text-xl font-bold text-slate-800 flex items-center gap-2">
                        <TableIcon className="w-5 h-5 text-indigo-600" />
                        Kết quả tích hợp
                      </h2>
                      {metadata.khoi && metadata.mon && (
                        <p className="text-xs font-medium text-slate-500 mt-1">
                          Môn: <span className="text-indigo-600">{metadata.mon}</span> • Khối: <span className="text-indigo-600">{metadata.khoi}</span>
                        </p>
                      )}
                    </div>
                    <div className="flex items-center gap-3">
                      <button 
                        onClick={generateDocx}
                        className="flex items-center gap-2 px-6 py-3 bg-indigo-600 border border-indigo-600 rounded-xl text-sm font-bold text-white hover:bg-indigo-700 transition-all shadow-lg shadow-indigo-100 active:scale-95"
                      >
                        <FileDown className="w-5 h-5" /> Tải file Word kết quả
                      </button>
                    </div>
                  </div>

                  <div ref={resultsRef} className="bg-white rounded-3xl shadow-2xl shadow-slate-200 border border-slate-100 overflow-hidden p-10 lg:p-16">
                    <div className="mb-12 text-center space-y-4">
                      <h1 className="text-3xl lg:text-4xl font-black text-slate-900 uppercase tracking-tight leading-tight">
                        KHUNG NỘI DUNG TÍCH HỢP GIÁO DỤC TRÍ TUỆ NHÂN TẠO
                      </h1>
                      <div className="flex items-center justify-center gap-4">
                        <span className="h-px w-12 bg-indigo-100" />
                        <p className="text-base font-bold text-indigo-600 uppercase tracking-[0.3em]">
                          Môn: {metadata.mon} — Khối: {metadata.khoi}
                        </p>
                        <span className="h-px w-12 bg-indigo-100" />
                      </div>
                    </div>
                    <div className="overflow-x-auto">
                      <table className="w-full border-collapse text-left table-fixed border border-slate-200">
                        <thead>
                          <tr className="bg-slate-50 border-b border-slate-200">
                            <th className="px-4 py-4 text-[11px] font-bold text-slate-400 uppercase tracking-wider w-[120px]">Chủ đề</th>
                            <th className="px-4 py-4 text-[11px] font-bold text-slate-400 uppercase tracking-wider w-[180px]">Tên bài học</th>
                            <th className="px-4 py-4 text-[11px] font-bold text-slate-400 uppercase tracking-wider w-[220px]">Mục tiêu bài học</th>
                            <th className="px-4 py-4 text-[11px] font-bold text-slate-400 uppercase tracking-wider w-[220px]">Mục tiêu tích hợp</th>
                            <th className="px-4 py-4 text-[11px] font-bold text-slate-400 uppercase tracking-wider w-[200px]">YCCĐ 3439</th>
                            <th className="px-4 py-4 text-[11px] font-bold text-slate-400 uppercase tracking-wider w-[450px]">Gợi ý các hoạt động</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {results.map((row, idx) => (
                            <tr key={idx} className="group hover:bg-slate-50/50 transition-colors">
                              <td className="px-4 py-6 align-top">
                                <span className="text-[10px] font-bold text-indigo-600 bg-indigo-50 px-2 py-1 rounded uppercase block text-center">{row.chuDe}</span>
                              </td>
                              <td className="px-4 py-6 align-top">
                                <p className="text-sm font-bold text-slate-900 leading-tight">{row.tenBaiHoc}</p>
                              </td>
                              <td className="px-4 py-6 align-top">
                                <p className="text-xs text-slate-600 leading-relaxed">{row.mucTieuBaiHoc}</p>
                              </td>
                              <td className="px-4 py-6 align-top">
                                <div className="p-3 bg-indigo-50/50 rounded-lg border border-indigo-100/50">
                                  <p className="text-xs font-medium text-indigo-900 leading-relaxed">{row.mucTieuTichHop}</p>
                                </div>
                              </td>
                              <td className="px-4 py-6 align-top">
                                <div className="p-2 bg-slate-50 rounded border border-slate-100">
                                  <p className="text-[10px] font-medium text-slate-600 leading-relaxed">{row.yccdTtheoKhung3439}</p>
                                </div>
                              </td>
                              <td className="px-4 py-6 align-top">
                                <div className="space-y-4 whitespace-pre-line text-[11px] text-slate-600 leading-relaxed font-sans bg-slate-50 p-4 rounded-xl border border-slate-100">
                                  {row.goiYHoatDong}
                                </div>
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </motion.div>
              ) : (
                <motion.div 
                  initial={{ opacity: 0 }}
                  animate={{ opacity: 1 }}
                  className="h-[600px] flex flex-col items-center justify-center text-center p-8 bg-white rounded-3xl border-2 border-dashed border-slate-200"
                >
                  <div className="w-20 h-20 bg-slate-50 rounded-full flex items-center justify-center mb-6">
                    <TableIcon className="w-10 h-10 text-slate-300" />
                  </div>
                  <h3 className="text-lg font-bold text-slate-800 mb-2">Chưa có dữ liệu phân tích</h3>
                  <p className="text-sm text-slate-500 max-w-sm leading-relaxed">
                    Tải lên các tệp Sách giáo khoa và Khung năng lực 3439 (PDF hoặc DOCX) để bắt đầu quá trình tích hợp nội dung AI vào chương trình giảng dạy.
                  </p>
                </motion.div>
              )}
            </AnimatePresence>
          </div>
      </main>

      {/* Print Styles */}
      <style>{`
        @media print {
          header, .lg\\:col-span-3, button { display: none !important; }
          .lg\\:col-span-9 { width: 100% !important; grid-column: span 12 !important; }
          body { background: white; }
          .bg-white { border: none !important; shadow: none !important; }
          table { font-size: 8pt; table-layout: auto !important; }
          .max-w-\\[1600px\\] { max-width: 100% !important; }
          .px-4 { padding: 0 !important; }
          td, th { padding: 4px !important; }
        }
      `}</style>
    </div>
  );
}
