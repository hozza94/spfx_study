import { AadHttpClient, IHttpClientOptions } from '@microsoft/sp-http';

export interface IChatMessage {
  role: 'user' | 'assistant';
  content: string;
  timestamp?: Date;
}

export default class AIChatService {
  private _httpClient: AadHttpClient;
  private _messages: IChatMessage[] = [];

  constructor(httpClient: AadHttpClient) {
    this._httpClient = httpClient;
  }

  public async sendMessage(message: string): Promise<string> {
    // Azure Function URL - 위에서 복사한 URL을 여기에 붙여넣으세요
    const azureFunctionUrl = 'https://spfx.azurewebsites.net/api/chat';
    
    this._messages.push({ role: 'user', content: message });

    const options: IHttpClientOptions = {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({
        messages: this._messages
      })
    };

    try {
      const response = await this._httpClient.post(azureFunctionUrl, AadHttpClient.configurations.v1, options);
      const data = await response.json();
      
      // AI 응답을 메시지 히스토리에 추가
      const aiResponse = data.choices[0].message.content;
      this._messages.push({ role: 'assistant', content: aiResponse });
      
      return aiResponse;
    } catch (error) {
      console.error('AI Chat error:', error);
      throw new Error('AI 응답을 가져오는데 실패했습니다.');
    }
  }

  public getMessages(): IChatMessage[] {
    return this._messages;
  }

  public clearMessages(): void {
    this._messages = [];
  }
}

