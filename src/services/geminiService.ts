import { GoogleGenAI, Type } from "@google/genai";
import type { ParsedDataObject, AnalysisResult, ActionPlanResult, SupportedActionType } from "../types";

// Resolve API key from Vite env (recommended) or fall back safely if running in other envs.
const rawEnv: any = typeof import.meta !== 'undefined'
    ? (import.meta as any).env
    : (typeof globalThis !== 'undefined' && (globalThis as any)['process'] ? (globalThis as any)['process'].env : {});
const apiKey = rawEnv?.VITE_GEMINI_API_KEY || rawEnv?.GEMINI_API_KEY || rawEnv?.API_KEY;

if (!apiKey) {
    // Do not construct the SDK client during module load if no API key is available.
    // Constructing the client in the browser without a key throws an error from the SDK.
    console.warn('No Gemini API key found in environment. AI calls will fail without a key.');
}

// Only construct the GoogleGenAI client if we have an API key. Otherwise keep `ai` null
// and let callers get a clear, handled error when they attempt to use it.
const ai = apiKey ? new GoogleGenAI({ apiKey }) : null as any;

const responseSchema = {
    type: Type.OBJECT,
    properties: {
        summary: {
            type: Type.STRING,
            description: "Một bản tóm tắt văn bản ngắn gọn, trả lời câu hỏi của người dùng dựa trên dữ liệu. Bản tóm tắt này nên bao gồm các giá trị đã tính toán nếu có."
        },
        chart: {
            type: Type.OBJECT,
            nullable: true,
            description: "Nếu người dùng yêu cầu biểu đồ hoặc hình ảnh trực quan, hãy cung cấp dữ liệu tại đây. Nếu không, trường này phải là null.",
            properties: {
                type: {
                    type: Type.STRING,
                    enum: ["bar", "line", "pie"],
                    description: "Loại biểu đồ sẽ hiển thị."
                },
                dataJson: {
                    type: Type.STRING,
                    description: "Một chuỗi JSON đại diện cho dữ liệu của biểu đồ, dưới dạng một mảng các đối tượng. Ví dụ: '[{\"Sản phẩm\":\"Laptop\",\"Doanh số\":1500},{\"Sản phẩm\":\"Bàn phím\",\"Doanh số\":120}]'"
                },
                categoryKey: {
                    type: Type.STRING,
                    description: "Khóa trong các đối tượng dữ liệu sẽ được sử dụng cho trục danh mục của biểu đồ (ví dụ: trục X cho biểu đồ cột)."
                },
                dataKeys: {
                    type: Type.ARRAY,
                    description: "Một mảng các khóa trong đối tượng dữ liệu đại diện cho các giá trị số sẽ được vẽ.",
                    items: { type: Type.STRING }
                }
            }
        }
    },
    required: ["summary"]
};

const supportedActionTypes: SupportedActionType[] = ["setRangeValues", "setFormula", "manualInstruction"];

const actionPlanSchema = {
    type: Type.OBJECT,
    properties: {
        summary: {
            type: Type.STRING,
            description: "Giải thích ngắn gọn kế hoạch chỉnh sửa dữ liệu."
        },
        autoRunRecommended: {
            type: Type.BOOLEAN,
            description: "True nếu kế hoạch phù hợp để tự động thực thi."
        },
        warnings: {
            type: Type.ARRAY,
            nullable: true,
            items: { type: Type.STRING },
            description: "Danh sách cảnh báo (nếu có)."
        },
        steps: {
            type: Type.ARRAY,
            items: {
                type: Type.OBJECT,
                properties: {
                    id: { type: Type.STRING },
                    title: { type: Type.STRING },
                    actionType: {
                        type: Type.STRING,
                        enum: supportedActionTypes,
                        description: "Loại hành động. Chỉ setRangeValues và setFormula có thể tự động chạy."
                    },
                    targetRange: {
                        type: Type.STRING,
                        nullable: true,
                        description: "Địa chỉ phạm vi Excel, vd 'Sheet1!B2:C10'."
                    },
                    rationale: {
                        type: Type.STRING,
                        description: "Lý do thực hiện bước này."
                    },
                    instructions: {
                        type: Type.STRING,
                        nullable: true,
                        description: "Hướng dẫn chi tiết cho người dùng nếu không thể tự động chạy."
                    },
                    autoExecutable: {
                        type: Type.BOOLEAN,
                        description: "True nếu có thể để add-in thực hiện."
                    },
                    cautionLevel: {
                        type: Type.STRING,
                        nullable: true,
                        enum: ["low", "medium", "high"]
                    },
                    payload: {
                        type: Type.OBJECT,
                        nullable: true,
                        properties: {
                            values: {
                                type: Type.ARRAY,
                                nullable: true,
                                items: {
                                    type: Type.ARRAY,
                                    items: {
                                        type: Type.STRING,
                                        description: "Mọi giá trị phải là chuỗi biểu diễn giá trị hiển thị hoặc số."
                                    }
                                },
                                description: "Bảng giá trị mới để ghi vào phạm vi. Duy trì kích thước chuẩn xác."
                            },
                            formula: {
                                type: Type.STRING,
                                nullable: true,
                                description: "Công thức Excel (vd '=SUM(A2:A10)')."
                            },
                            notes: {
                                type: Type.STRING,
                                nullable: true
                            }
                        }
                    }
                },
                required: ["id", "title", "actionType", "rationale", "autoExecutable"]
            }
        }
    },
    required: ["summary", "autoRunRecommended", "steps"]
};


export const askGemini = async (data: ParsedDataObject, query: string): Promise<AnalysisResult> => {
    if (!ai) {
        // Provide a clear, localized error so callers (UI) can display it.
        throw new Error('No Gemini API key configured. Please set VITE_GEMINI_API_KEY and rebuild the app.');
    }
    const prompt = `
        Bạn là một chuyên gia phân tích dữ liệu được tích hợp trong một Add-in của Excel.
        Bạn sẽ được cung cấp một bộ dữ liệu và một câu hỏi từ người dùng.
        Nhiệm vụ của bạn là phân tích dữ liệu và cung cấp câu trả lời ngắn gọn, và nếu được yêu cầu, hãy cấu trúc dữ liệu cho một biểu đồ.

        Bộ dữ liệu có cấu trúc cột sau (từ các tiêu đề được cung cấp):
        --- NGỮ CẢNH TIÊU ĐỀ ---
        ${data.fullHeader}
        --- KẾT THÚC NGỮ CẢNH TIÊU ĐỀ ---

        Đây là dữ liệu ở định dạng JSON:
        --- BỘ DỮ LIỆU ---
        ${JSON.stringify(data.rows, null, 2)}
        --- KẾT THÚC BỘ DỮ LIỆU ---

        Đây là câu hỏi của người dùng:
        --- CÂU HỎI CỦA NGƯỜI DÙNG ---
        "${query}"
        --- KẾT THÚC CÂU HỎI CỦA NGƯỜI DÙNG ---

        Vui lòng cung cấp phản hồi của bạn theo định dạng JSON đã chỉ định.
        - 'summary' phải là một câu trả lời rõ ràng, dễ đọc cho người dùng.
        - Chỉ điền vào đối tượng 'chart' nếu người dùng yêu cầu một cách rõ ràng về biểu diễn trực quan (như 'biểu đồ', 'vẽ đồ thị', 'đồ thị', 'trực quan hóa').
        - Nếu tạo biểu đồ, dữ liệu biểu đồ PHẢI là một chuỗi được mã hóa JSON trong trường 'dataJson'.
        - Đối với dữ liệu bên trong chuỗi 'dataJson', hãy đảm bảo các giá trị số được định dạng là số, không phải chuỗi.
        - Đối với biểu đồ tròn, 'categoryKey' là nhãn cho mỗi lát cắt, và mục đầu tiên trong 'dataKeys' là giá trị.
    `;

    try {
        const response = await ai.models.generateContent({
            model: "gemini-2.5-flash",
            contents: prompt,
            config: {
                responseMimeType: "application/json",
                responseSchema: responseSchema,
            },
        });
        
        const jsonText = response.text.trim();
        const parsedResult = JSON.parse(jsonText);
        
        // Data parsing and cleaning
        if (parsedResult.chart && parsedResult.chart.dataJson) {
            try {
                const chartData = JSON.parse(parsedResult.chart.dataJson);
                
                // Data cleaning: Gemini might return numbers as strings in JSON.
                if (Array.isArray(chartData)) {
                    chartData.forEach((row: any) => {
                        for (const key in row) {
                            const value = row[key];
                            // Check if it's a numeric string that can be safely converted
                            if (typeof value === 'string') {
                                const num = parseFloat(value);
                                if (!isNaN(num) && isFinite(num) && String(num) === value) {
                                    row[key] = num;
                                }
                            }
                        }
                    });
                }
                
                // Add the parsed data to the chart object for the UI
                parsedResult.chart.data = chartData;
                delete parsedResult.chart.dataJson;
            } catch (e) {
                console.error("Failed to parse chart data JSON from model:", e);
                // If parsing fails, nullify the chart to prevent crashes.
                parsedResult.chart = null; 
            }
        }
        
        return parsedResult as AnalysisResult;

    } catch (error: any) {
        console.error("Error calling Gemini API:", error);
        throw new Error("Không nhận được phản hồi từ AI. " + error.message);
    }
};

export const requestDataChangePlan = async (data: ParsedDataObject, request: string): Promise<ActionPlanResult> => {
    if (!ai) {
        throw new Error('No Gemini API key configured. Please set VITE_GEMINI_API_KEY and rebuild the app.');
    }

    const metadata = data.metadata;
    const columnMapText = metadata?.columnRangeMap
        ? Object.entries(metadata.columnRangeMap)
            .map(([name, addr]) => `- ${name}: ${addr}`)
            .join('\n')
        : 'Không có bản đồ cột. Chỉ trả về manualInstruction.';

    const rangeInfo = metadata
        ? `Phạm vi dữ liệu gốc: ${metadata.rangeAddress || 'Không rõ'}
Số hàng tiêu đề: ${metadata.headerRowCount}
Số hàng dữ liệu: ${metadata.dataRowCount}
BẢN ĐỒ CỘT (chỉ sử dụng các targetRange này khi cần thao tác cột tương ứng):
${columnMapText}`
        : 'Không có thông tin phạm vi. Mọi bước phải manualInstruction.';

    const prompt = `
        Bạn là một trợ lý trong Add-in Excel có thể trực tiếp chỉnh sửa dữ liệu nếu được cung cấp kế hoạch rõ ràng.
        Dữ liệu đang phân tích:
        --- TIÊU ĐỀ ---
        ${data.fullHeader}
        --- DỮ LIỆU ---
        ${JSON.stringify(data.rows, null, 2)}
        --- PHẠM VI ---
        ${rangeInfo}
        --- YÊU CẦU ---
        "${request}"

        Hãy tạo kế hoạch JSON theo schema đã khai báo.
        Quy tắc:
        - Chỉ dùng actionType "setRangeValues" khi bạn cung cấp đầy đủ ma trận giá trị khớp kích thước targetRange.
        - Chỉ dùng "setFormula" cho phạm vi đơn (vd B2) với payload.formula là công thức duy nhất nên áp dụng.
        - Nếu không thể tự động chạy, đặt actionType thành "manualInstruction" và autoExecutable=false.
        - targetRange bắt buộc phải khớp với các địa chỉ được liệt kê trong BẢN ĐỒ CỘT hoặc là tập con của phạm vi dữ liệu gốc. Không tự suy đoán "A/B/C" nếu khác với bản đồ.
        - Cung cấp mô tả lý do trong rationale, và cảnh báo trong warnings nếu có rủi ro.
    `;

    try {
        const response = await ai.models.generateContent({
            model: "gemini-2.5-flash",
            contents: prompt,
            config: {
                responseMimeType: "application/json",
                responseSchema: actionPlanSchema,
            },
        });

        const raw = response.text.trim();
        const parsed = JSON.parse(raw);

        if (Array.isArray(parsed.steps)) {
            parsed.steps = parsed.steps.map((step: any, index: number) => {
                const normalizedActionType: SupportedActionType = supportedActionTypes.includes(step.actionType as SupportedActionType)
                    ? step.actionType as SupportedActionType
                    : 'manualInstruction';

                const normalized = {
                    id: step.id || `step-${index + 1}`,
                    title: step.title || `Bước ${index + 1}`,
                    actionType: normalizedActionType,
                    targetRange: step.targetRange || undefined,
                    rationale: step.rationale || '',
                    instructions: step.instructions || undefined,
                    autoExecutable: Boolean(step.autoExecutable && normalizedActionType !== 'manualInstruction'),
                    cautionLevel: step.cautionLevel || undefined,
                    payload: step.payload || null,
                };

                if (normalized.payload?.values) {
                    normalized.payload.values = normalized.payload.values.map((row: any[]) =>
                        Array.isArray(row) ? row.map((value) => {
                            if (value === null || value === undefined) return null;
                            const num = Number(value);
                            return Number.isFinite(num) && String(num) === String(value) ? num : value;
                        }) : row
                    );
                }

                return normalized;
            });
        }

        if (!Array.isArray(parsed.warnings)) {
            parsed.warnings = undefined;
        }

        return parsed as ActionPlanResult;
    } catch (error: any) {
        console.error("Error requesting change plan:", error);
        throw new Error("Không thể tạo kế hoạch chỉnh sửa dữ liệu. " + error.message);
    }
};
