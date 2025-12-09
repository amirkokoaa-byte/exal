import { GoogleGenAI, Type } from "@google/genai";
import { ExcelSolution } from "../types";

const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });

const SYSTEM_INSTRUCTION = `
You are "Excel Formula AI", a specialized assistant for Excel.
Your goal is to provide accurate, verified Excel formulas and professional templates.

Capabilities:
1. Bilingual: Detect if the query is in Arabic or English. Respond in the same language.
2. Accuracy: Use Error Handling (IFERROR) for complex formulas.
3. Templates: Design a simple, logical structure for the data. Include Data Validation (dropdowns) and Chart suggestions where appropriate.
4. Complexity: Assess if the formula is Simple, Moderate, or Complex.

Output Requirement:
You MUST return a JSON object strictly adhering to the schema.
`;

export const generateExcelSolution = async (query: string): Promise<ExcelSolution> => {
  try {
    const response = await ai.models.generateContent({
      model: "gemini-2.5-flash",
      contents: query,
      config: {
        systemInstruction: SYSTEM_INSTRUCTION,
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            formula: {
              type: Type.STRING,
              description: "The verified Excel formula (always in English syntax). Example: =SUM(A1:A10)",
            },
            explanation: {
              type: Type.STRING,
              description: "A clear explanation of how the formula works, in the detected language of the query.",
            },
            complexity: {
              type: Type.STRING,
              enum: ["Simple", "Moderate", "Complex"],
              description: "The complexity level of the formula.",
            },
            steps: {
              type: Type.ARRAY,
              items: { type: Type.STRING },
              description: "Step-by-step guide to implement the formula, in the detected language.",
            },
            language: {
              type: Type.STRING,
              enum: ["en", "ar"],
              description: "The detected language code of the user query.",
            },
            warnings: {
              type: Type.ARRAY,
              items: { type: Type.STRING },
              description: "Any specific version requirements or potential pitfalls.",
            },
            template: {
              type: Type.OBJECT,
              description: "Data to construct a ready-to-use Excel template.",
              properties: {
                title: { type: Type.STRING },
                description: { type: Type.STRING },
                headers: { 
                  type: Type.ARRAY, 
                  items: { type: Type.STRING },
                  description: "Column headers for the template." 
                },
                sampleRow: { 
                  type: Type.ARRAY, 
                  items: { type: Type.STRING },
                  description: "One row of example data matching the headers." 
                },
                printSettings: {
                  type: Type.OBJECT,
                  properties: {
                    orientation: { type: Type.STRING, enum: ["Portrait", "Landscape"] },
                    pageSize: { type: Type.STRING, enum: ["A4", "Legal"] }
                  }
                }
              },
              required: ["title", "headers", "sampleRow", "printSettings"]
            },
            validations: {
              type: Type.ARRAY,
              description: "Data validation rules for the template columns.",
              items: {
                type: Type.OBJECT,
                properties: {
                  targetColumnIndex: { type: Type.INTEGER, description: "Index of the column in 'headers' array (0-based) to apply validation to." },
                  type: { type: Type.STRING, enum: ["list", "whole", "decimal", "date"] },
                  formula1: { type: Type.STRING, description: "For 'list', comma separated values. For others, the min value or condition." },
                  promptTitle: { type: Type.STRING, description: "Title for the input message." },
                  prompt: { type: Type.STRING, description: "Input message to guide the user." }
                },
                required: ["targetColumnIndex", "type", "formula1"]
              }
            },
            chartRecommendation: {
              type: Type.OBJECT,
              description: "Recommendation for a chart to visualize the data.",
              properties: {
                type: { type: Type.STRING, enum: ["Column", "Line", "Pie", "Bar"] },
                title: { type: Type.STRING },
                dataColumns: { type: Type.ARRAY, items: { type: Type.INTEGER }, description: "Indices of columns to use in the chart." },
                explanation: { type: Type.STRING }
              },
              required: ["type", "title", "dataColumns", "explanation"]
            },
            conditionalFormatting: {
              type: Type.ARRAY,
              description: "Suggestions for conditional formatting.",
              items: {
                type: Type.OBJECT,
                properties: {
                  targetColumnIndex: { type: Type.INTEGER },
                  condition: { type: Type.STRING, description: "The condition description e.g. 'Values > 100'" },
                  format: { type: Type.STRING, description: "The visual style e.g. 'Red text'" }
                },
                required: ["targetColumnIndex", "condition", "format"]
              }
            }
          },
          required: ["formula", "explanation", "steps", "language", "template", "complexity"]
        }
      }
    });

    const text = response.text;
    if (!text) throw new Error("No response from AI");
    
    return JSON.parse(text) as ExcelSolution;
  } catch (error) {
    console.error("Gemini API Error:", error);
    throw new Error("Failed to generate Excel solution. Please try again.");
  }
};