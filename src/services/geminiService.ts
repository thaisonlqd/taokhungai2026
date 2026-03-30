import { GoogleGenAI, Type } from "@google/genai";
import * as mammoth from "mammoth";
import { InputData, QuestionConfig } from "../types";
import { DEFAULT_MODEL, SYSTEM_INSTRUCTION } from "../constants";

let apiKey = "";

export const getApiKey = () => apiKey || process.env.GEMINI_API_KEY || "";
export const setApiKey = (key: string) => {
  apiKey = key;
};

export const extractTextFromFile = async (file: File): Promise<string> => {
  if (file.type === "application/pdf") {
    // For PDF, we'll return a placeholder or handle it via inlineData in the AI call.
    // However, for text extraction, we can't easily do it client-side without a heavy library.
    // We'll return a note that it's a PDF.
    return `[Nội dung tệp PDF: ${file.name}]`; 
  } else if (file.name.endsWith(".docx") || file.type === "application/vnd.openxmlformats-officedocument.wordprocessingml.document") {
    const arrayBuffer = await file.arrayBuffer();
    const result = await mammoth.extractRawText({ arrayBuffer });
    return result.value;
  } else {
    return await file.text();
  }
};

export const extractInfoFromDocument = async (files: File[], model: string = DEFAULT_MODEL) => {
  const ai = new GoogleGenAI({ apiKey });
  
  // Prepare file parts
  const fileParts = await Promise.all(files.map(async (file) => {
    if (file.type === "application/pdf") {
      const base64 = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.readAsDataURL(file);
        reader.onload = () => resolve((reader.result as string).split(',')[1]);
        reader.onerror = reject;
      });
      return { inlineData: { data: base64, mimeType: "application/pdf" } };
    } else {
      const text = await extractTextFromFile(file);
      return { text: `Nội dung tệp ${file.name}:\n${text}` };
    }
  }));

  const response = await ai.models.generateContent({
    model,
    contents: [
      {
        parts: [
          { text: "Phân tích các tài liệu sau và trích xuất thông tin về: Môn học, Khối lớp, Danh sách các chủ đề và bài học chính." },
          ...fileParts
        ]
      }
    ],
    config: {
      systemInstruction: SYSTEM_INSTRUCTION,
      responseMimeType: "application/json",
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          mon: { type: Type.STRING },
          khoi: { type: Type.STRING },
          chapters: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                title: { type: Type.STRING },
                lessons: {
                  type: Type.ARRAY,
                  items: {
                    type: Type.OBJECT,
                    properties: {
                      title: { type: Type.STRING },
                      content: { type: Type.STRING, description: "Tóm tắt ngắn gọn nội dung bài học" }
                    }
                  }
                }
              }
            }
          }
        }
      }
    }
  });

  return JSON.parse(response.text);
};

export const generateStep1Matrix = async (data: any, model: string = DEFAULT_MODEL) => {
  const ai = new GoogleGenAI({ apiKey });
  
  const response = await ai.models.generateContent({
    model,
    contents: [
      {
        parts: [
          { text: `Dựa trên dữ liệu sau, hãy tạo Ma trận tích hợp AI. 
          Dữ liệu: ${JSON.stringify(data)}
          
          Yêu cầu: Với mỗi bài học, hãy xác định mục tiêu tích hợp AI và Yêu cầu cần đạt tương ứng từ Khung 3439.` }
        ]
      }
    ],
    config: {
      systemInstruction: SYSTEM_INSTRUCTION,
      responseMimeType: "application/json",
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          matrix: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                chuDe: { type: Type.STRING },
                tenBaiHoc: { type: Type.STRING },
                mucTieuBaiHoc: { type: Type.STRING },
                mucTieuTichHop: { type: Type.STRING },
                yccdTtheoKhung3439: { type: Type.STRING }
              }
            }
          }
        }
      }
    }
  });

  return JSON.parse(response.text);
};

export const generateStep2Specs = async (matrixData: any, model: string = DEFAULT_MODEL) => {
  const ai = new GoogleGenAI({ apiKey });
  
  const response = await ai.models.generateContent({
    model,
    contents: [
      {
        parts: [
          { text: `Dựa trên Ma trận tích hợp AI sau, hãy xây dựng Bảng đặc tả chi tiết cho các hoạt động tích hợp AI.
          Ma trận: ${JSON.stringify(matrixData)}
          
          Yêu cầu: Với mỗi bài học, hãy gợi ý các hoạt động cụ thể, ví dụ minh họa và công cụ hỗ trợ.` }
        ]
      }
    ],
    config: {
      systemInstruction: SYSTEM_INSTRUCTION,
      responseMimeType: "application/json",
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          specs: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                tenBaiHoc: { type: Type.STRING },
                goiYHoatDong: { type: Type.STRING, description: "Mô tả chi tiết các hoạt động, ví dụ và công cụ" }
              }
            }
          }
        }
      }
    }
  });

  return JSON.parse(response.text);
};

export const generateStep3Exam = async (specsData: any, config: QuestionConfig, model: string = DEFAULT_MODEL) => {
  const ai = new GoogleGenAI({ apiKey });
  
  const response = await ai.models.generateContent({
    model,
    contents: [
      {
        parts: [
          { text: `Dựa trên Bảng đặc tả sau, hãy tạo một bộ câu hỏi/bài tập đánh giá năng lực AI của học sinh.
          Đặc tả: ${JSON.stringify(specsData)}
          Cấu hình: ${JSON.stringify(config)}
          
          Yêu cầu: Tạo ${config.count} câu hỏi loại ${config.type} với độ khó ${config.difficulty}.` }
        ]
      }
    ],
    config: {
      systemInstruction: SYSTEM_INSTRUCTION,
      responseMimeType: "application/json",
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          exam: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                question: { type: Type.STRING },
                options: { type: Type.ARRAY, items: { type: Type.STRING }, description: "Chỉ dành cho câu hỏi trắc nghiệm" },
                answer: { type: Type.STRING },
                explanation: { type: Type.STRING }
              }
            }
          }
        }
      }
    }
  });

  return JSON.parse(response.text);
};

export const convertMatrixFileToHtml = (matrix: any[]) => {
  let html = `<table border="1" style="width:100%; border-collapse: collapse;">
    <thead>
      <tr style="background-color: #f2f2f2;">
        <th>Chủ đề</th>
        <th>Tên bài học</th>
        <th>Mục tiêu bài học</th>
        <th>Mục tiêu tích hợp</th>
        <th>YCCĐ 3439</th>
      </tr>
    </thead>
    <tbody>`;
  
  matrix.forEach(row => {
    html += `<tr>
      <td>${row.chuDe}</td>
      <td>${row.tenBaiHoc}</td>
      <td>${row.mucTieuBaiHoc}</td>
      <td>${row.mucTieuTichHop}</td>
      <td>${row.yccdTtheoKhung3439}</td>
    </tr>`;
  });

  html += `</tbody></table>`;
  return html;
};
