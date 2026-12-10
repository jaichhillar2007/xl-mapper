import { GoogleGenAI } from "@google/genai";

export class Chat {
  ai = undefined;
  constructor() {
    this.ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });
  }

  async ask(prompt) {
    console.log(`prompt = ${prompt}`);
    let response = await this.ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: prompt,
    });
    return response;
  }
}
