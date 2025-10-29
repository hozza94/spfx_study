import { DisplayMode, Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { AadHttpClient } from '@microsoft/sp-http';
import styles from './AIChatWebPart.module.scss';
import './AIChatWebPart.css';
import AIChatService from './AIChatService';

export interface IAIChatWebPartProps { }

export default class AIChatWebPart extends BaseClientSideWebPart<IAIChatWebPartProps> {
  private _chatService: AIChatService | undefined;
  private _messages: Array<{ role: string; content: string }> = [];
  private _isInitialized: boolean = false;
  
  public render(): void {
    if (!this._isInitialized) {
      this.domElement.innerHTML = '<div style="padding: 20px;">초기화 중...</div>';
      return;
    }
    this.domElement.innerHTML = `
      <div class="${styles.aiChat}">
        <div style="padding: 20px; max-width: 800px; margin: 0 auto;">
          <h2 style="margin-bottom: 20px; color: #323130;">🤖 AI 채팅</h2>
          
          <div id="chatMessages" style="
            height: 400px; 
            overflow-y: auto; 
            border: 1px solid #ddd; 
            padding: 15px; 
            margin-bottom: 15px;
            background: #f9f9f9;
            border-radius: 4px;
          ">
            <div style="text-align: center; color: #888; padding: 20px;">
              메시지를 입력하고 전송하세요!
            </div>
          </div>
          
          <div style="display: flex; gap: 10px;">
            <input 
              type="text" 
              id="messageInput" 
              placeholder="메시지를 입력하세요..."
              style="
                flex: 1; 
                padding: 12px; 
                border: 1px solid #ddd; 
                border-radius: 4px;
                font-size: 14px;
              "
              onkeypress="if(event.key === 'Enter') this.nextElementSibling.click()"
            />
            <button 
              id="sendButton" 
              style="
                padding: 12px 24px; 
                background: #0078d4; 
                color: white; 
                border: none; 
                border-radius: 4px;
                cursor: pointer;
                font-size: 14px;
              "
            >
              전송
            </button>
          </div>
        </div>
      </div>`;
    
    this.attachEventListeners();
  }
  
  private attachEventListeners(): void {
    const sendButton = this.domElement.querySelector('#sendButton');
    const messageInput = this.domElement.querySelector('#messageInput') as HTMLInputElement;
    const chatMessages = this.domElement.querySelector('#chatMessages');
    
    sendButton?.addEventListener('click', async () => {
      const message = messageInput?.value?.trim();
      if (!message) return;
      
      // 사용자 메시지 추가
      this.addMessage('user', message);
      messageInput!.value = '';
      
      // 전송 버튼 비활성화
      (sendButton as HTMLButtonElement).disabled = true;
      (sendButton as HTMLButtonElement).textContent = '전송 중...';
      
      try {
        // AI 서비스 호출
        if (!this._chatService) {
          throw new Error('AI 서비스가 초기화되지 않았습니다.');
        }
        const response = await this._chatService.sendMessage(message);
        this.addMessage('assistant', response);
        
      } catch (error) {
        console.error(error);
        this.addMessage('assistant', '오류가 발생했습니다. 다시 시도해주세요.');
      } finally {
        (sendButton as HTMLButtonElement).disabled = false;
        (sendButton as HTMLButtonElement).textContent = '전송';
      }
    });
  }
  
  private addMessage(role: string, content: string): void {
    const chatMessages = this.domElement.querySelector('#chatMessages');
    
    // 처음 메시지면 안내 문구 제거
    if (chatMessages?.children.length === 1) {
      chatMessages.innerHTML = '';
    }
    
    const messageDiv = document.createElement('div');
    messageDiv.style.cssText = `
      margin-bottom: 15px;
      padding: 12px;
      border-radius: 8px;
      background: ${role === 'user' ? '#0078d4' : '#fff'};
      color: ${role === 'user' ? 'white' : 'black'};
      text-align: ${role === 'user' ? 'right' : 'left'};
      box-shadow: 0 2px 4px rgba(0,0,0,0.1);
      max-width: 80%;
      margin-left: ${role === 'user' ? 'auto' : '0'};
      margin-right: 0;
      word-wrap: break-word;
    `;
    
    messageDiv.innerHTML = `
      <div style="font-size: 12px; opacity: 0.8; margin-bottom: 4px;">
        ${role === 'user' ? '나' : 'AI'}
      </div>
      <div>${content}</div>
    `;
    
    chatMessages?.appendChild(messageDiv);
    
    // 스크롤을 맨 아래로
    if (chatMessages) {
      chatMessages.scrollTop = chatMessages.scrollHeight;
    }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected async onInit(): Promise<void> {
    try {
      // AI 서비스 초기화
      const httpClient = await this.context.aadHttpClientFactory.getClient('00000003-0000-0000-c000-000000000000');
      this._chatService = new AIChatService(httpClient);
      this._isInitialized = true;
      this.render();
    } catch (error) {
      console.error('초기화 오류:', error);
      this._isInitialized = true;
      this.render();
    }
    return Promise.resolve();
  }
}

