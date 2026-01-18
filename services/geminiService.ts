
import { GoogleGenAI, Type } from "@google/genai";
import { EbookData, TextModelType, ImageModelType, TypographyConfig } from "../types";

export interface StyleVariation extends TypographyConfig {
  themeName: string;
}

export const geminiService = {
  async analyzeAndStructureDocument(parts: any[], model: TextModelType, editorNotes?: string): Promise<EbookData> {
    const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });
    
    const refinementInstruction = editorNotes 
      ? `\n\nADDITIONAL EDITOR NOTES TO FOLLOW: "${editorNotes}". Adjust the content and structure based on these instructions.` 
      : "";

    const response = await ai.models.generateContent({
      model: model,
      contents: [
        {
          parts: [
            ...parts,
            {
              text: `Act as a professional ebook editor. Analyze the provided document content and transform it into a structured ebook. 
              Extract the title, author (if present, else suggest one), genre, and split the content into logical chapters with titles.
              Improve the flow and formatting for a professional digital reader while keeping the original intent. 
              Ensure the chapter content is substantial and well-formatted.${refinementInstruction}
              Return the data in a clean JSON format.`
            }
          ]
        }
      ],
      config: {
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            title: { type: Type.STRING },
            author: { type: Type.STRING },
            genre: { type: Type.STRING },
            synopsis: { type: Type.STRING },
            chapters: {
              type: Type.ARRAY,
              items: {
                type: Type.OBJECT,
                properties: {
                  title: { type: Type.STRING },
                  content: { type: Type.STRING },
                },
                required: ["title", "content"]
              }
            }
          },
          required: ["title", "author", "chapters", "synopsis"]
        }
      }
    });

    const text = response.text;
    if (!text) throw new Error("No response from AI");
    return JSON.parse(text);
  },

  async getStyleVariations(title: string, genre: string, availableFonts: { name: string, class: string }[]): Promise<StyleVariation[]> {
    const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });
    const fontList = availableFonts.map(f => f.class).join(", ");
    
    const response = await ai.models.generateContent({
      model: 'gemini-3-flash-preview',
      contents: `For the book "${title}" (${genre}), suggest 5 distinct professional typography themes.
      Available font classes: ${fontList}.
      For each variation, provide:
      1. themeName (e.g., "The Classic", "Modern Digital", "Minimalist Poetry")
      2. titleFont (must be from the list)
      3. bodyFont (must be from the list)
      4. titleSize (32-48)
      5. bodySize (16-20)
      6. pageNumberStyle ('standard', 'roman', or 'chapter-page')
      
      Return as a JSON array of objects.`,
      config: {
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              themeName: { type: Type.STRING },
              titleFont: { type: Type.STRING },
              bodyFont: { type: Type.STRING },
              titleSize: { type: Type.NUMBER },
              bodySize: { type: Type.NUMBER },
              pageNumberStyle: { type: Type.STRING }
            },
            required: ["themeName", "titleFont", "bodyFont", "titleSize", "bodySize", "pageNumberStyle"]
          }
        }
      }
    });

    return JSON.parse(response.text || "[]");
  },

  async suggestStyling(title: string, genre: string, availableFonts: { name: string, class: string }[]): Promise<Partial<TypographyConfig>> {
    const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });
    const fontNames = availableFonts.map(f => f.name).join(", ");
    
    const response = await ai.models.generateContent({
      model: 'gemini-3-flash-preview',
      contents: `Based on a book titled "${title}" in the "${genre}" genre, suggest the best font classes and sizes for a professional ebook. 
      Available font names: ${fontNames}. 
      Provide the corresponding 'class' for titleFont and bodyFont from the available list.
      Select sizes (titleSize between 30-48, bodySize between 16-22).
      Return JSON.`,
      config: {
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.OBJECT,
          properties: {
            titleFont: { type: Type.STRING, description: "The font class for titles (e.g. font-stix)" },
            bodyFont: { type: Type.STRING, description: "The font class for body text" },
            titleSize: { type: Type.NUMBER },
            bodySize: { type: Type.NUMBER },
          },
          required: ["titleFont", "bodyFont", "titleSize", "bodySize"]
        }
      }
    });

    return JSON.parse(response.text || "{}");
  },

  async generateCover(title: string, genre: string, model: ImageModelType): Promise<string> {
    const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });
    const prompt = `A professional, high-quality minimalist ebook cover for a book titled "${title}" in the ${genre} genre. Artistic, clean typography, cinematic lighting, avoid text on image besides the vibe of the cover. 1K resolution. High contrast and premium feel.`;
    
    const response = await ai.models.generateContent({
      model: model,
      contents: {
        parts: [{ text: prompt }]
      },
      config: {
        imageConfig: {
          aspectRatio: "3:4",
          ...(model === 'gemini-3-pro-image-preview' ? { imageSize: "1K" } : {})
        }
      }
    });

    for (const part of response.candidates?.[0]?.content?.parts || []) {
      if (part.inlineData) {
        return `data:image/png;base64,${part.inlineData.data}`;
      }
    }
    
    throw new Error("Failed to generate cover image");
  }
};
