/**
 * AI Service for document processing
 * 
 * This POC uses a simple API structure. In production, you would:
 * 1. Use a backend server to protect API keys
 * 2. Implement proper error handling and retries
 * 3. Add rate limiting and caching
 */

export interface AIResponse {
  text: string;
  usage?: {
    promptTokens: number;
    completionTokens: number;
  };
}

export class AIService {
  private apiEndpoint: string;
  
  constructor(apiEndpoint?: string) {
    // In production, this should point to your backend
    this.apiEndpoint = apiEndpoint || '/api/ai';
  }
  
  async process(action: string, text: string, param?: string): Promise<string> {
    const prompt = this.buildPrompt(action, text, param);
    
    // For POC: simulate API call
    // In production, replace with actual API call
    if (this.isDevMode()) {
      return this.mockResponse(action, text);
    }
    
    return this.callAPI(prompt);
  }
  
  private buildPrompt(action: string, text: string, param?: string): string {
    const prompts: Record<string, string> = {
      rewrite: `Rewrite the following text to improve clarity, flow, and readability while maintaining the original meaning:\n\n${text}`,
      
      grammar: `Fix any grammar, spelling, and punctuation errors in the following text. Only make necessary corrections:\n\n${text}`,
      
      summarize: `Summarize the following text concisely while retaining the key points:\n\n${text}`,
      
      expand: `Expand on the following text by adding more detail, examples, or explanation:\n\n${text}`,
      
      tone: `Rewrite the following text in a ${param} tone while maintaining the core message:\n\n${text}`,
      
      custom: `${param}\n\nText to modify:\n${text}`
    };
    
    return prompts[action] || prompts.rewrite;
  }
  
  private async callAPI(prompt: string): Promise<string> {
    const response = await fetch(this.apiEndpoint, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ prompt })
    });
    
    if (!response.ok) {
      throw new Error(`API error: ${response.statusText}`);
    }
    
    const data: AIResponse = await response.json();
    return data.text;
  }
  
  private isDevMode(): boolean {
    return window.location.hostname === 'localhost';
  }
  
  /**
   * Mock responses for development/demo
   * Remove this in production
   */
  private mockResponse(action: string, text: string): Promise<string> {
    return new Promise((resolve) => {
      setTimeout(() => {
        const responses: Record<string, string> = {
          rewrite: this.mockRewrite(text),
          grammar: this.mockGrammar(text),
          summarize: this.mockSummarize(text),
          expand: this.mockExpand(text),
          tone: text, // Would normally transform tone
          custom: text // Would normally apply custom instruction
        };
        
        resolve(responses[action] || text);
      }, 1500); // Simulate API latency
    });
  }
  
  private mockRewrite(text: string): string {
    // Simple mock: capitalize sentences properly and clean up
    return text
      .split('. ')
      .map(s => s.charAt(0).toUpperCase() + s.slice(1))
      .join('. ')
      .trim();
  }
  
  private mockGrammar(text: string): string {
    // Simple mock: basic cleanup
    return text
      .replace(/\s+/g, ' ')
      .replace(/\s+\./g, '.')
      .replace(/\s+,/g, ',')
      .trim();
  }
  
  private mockSummarize(text: string): string {
    // Simple mock: take first 100 chars
    const summary = text.substring(0, 100);
    return summary + (text.length > 100 ? '...' : '');
  }
  
  private mockExpand(text: string): string {
    // Simple mock: add a placeholder expansion
    return text + '\n\nFurthermore, this point can be elaborated upon with additional context and supporting details.';
  }
}

// Singleton instance
let instance: AIService | null = null;

export function getAIService(): AIService {
  if (!instance) {
    instance = new AIService();
  }
  return instance;
}
