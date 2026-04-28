import { GoogleGenAI, Type } from "@google/genai";

const API_KEY = process.env.GEMINI_API_KEY || "";
const ai = new GoogleGenAI({ apiKey: API_KEY });

async function sleep(ms: number) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

async function withRetry<T>(fn: () => Promise<T>, retries = 5): Promise<T> {
  for (let i = 0; i < retries; i++) {
    try {
      return await fn();
    } catch (error: any) {
      const isQuotaError = error?.message?.includes("quota") || error?.message?.includes("429");
      
      if (isQuotaError && i < retries - 1) {
        // Exponential backoff: 2s, 4s, 8s, 16s... + jitter
        const delay = Math.pow(2, i + 1) * 1000 + Math.random() * 1000;
        console.warn(`Gemini API quota exceeded. Retrying in ${Math.round(delay)}ms... (Attempt ${i + 1}/${retries})`);
        await sleep(delay);
        continue;
      }
      
      if (isQuotaError) {
        throw new Error("Limite de quota atteinte (RPM/TPM). Veuillez patienter 30 à 60 secondes avant de réessayer. Si le problème persiste, vérifiez votre facturation sur Google Cloud Console.");
      }
      
      throw error;
    }
  }
  throw new Error("Échec de la communication avec l'IA après plusieurs tentatives de reconnexion.");
}

export async function generateResponse(prompt: string, history: { role: string; content: string }[]) {
  return withRetry(async () => {
    const model = "gemini-3-flash-preview";
    const contents = history.map(msg => ({
      role: msg.role === "user" ? "user" : "model",
      parts: [{ text: msg.content }]
    }));
    contents.push({ role: "user", parts: [{ text: prompt }] });

    const response = await ai.models.generateContent({
      model,
      contents,
      config: {
        systemInstruction: "You are a helpful and concise AI assistant. Provide clear and accurate information.",
      }
    });
    return response.text;
  });
}

export async function analyzeInvoices(images: { base64: string, mimeType: string }[], prompt: string, schema: any) {
  return withRetry(async () => {
    const imageParts = images.map(img => ({
      inlineData: { data: img.base64, mimeType: img.mimeType }
    }));

    const response = await ai.models.generateContent({
      model: 'gemini-2.5-flash',
      contents: { parts: [...imageParts, { text: prompt }] },
      config: {
        responseMimeType: "application/json",
        responseSchema: schema
      }
    });
    return response.text;
  });
}

export async function generateAuditReport(prompt: string, schema: any) {
  return withRetry(async () => {
    const response = await ai.models.generateContent({
      model: 'gemini-2.5-flash',
      contents: prompt,
      config: {
        responseMimeType: "application/json",
        responseSchema: schema
      }
    });
    return response.text;
  });
}
