/**
 * SharePoint Framework 라이브러리 import
 * - DisplayMode: 웹파트가 편집 모드인지 보기 모드인지 구분
 * - Version: 버전 관리용
 * - BaseClientSideWebPart: SPFx 웹파트의 기본 클래스
 * - AadHttpClient: Azure AD 인증된 HTTP 요청용
 */
import { DisplayMode, Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { AadHttpClient } from '@microsoft/sp-http';
import styles from './AIChatWebPart.module.scss';
import './AIChatWebPart.css';
import AIChatService from './AIChatService';

/**
 * 웹파트의 속성 인터페이스
 * 현재는 속성이 없지만, 향후 설정 가능한 옵션을 추가할 수 있음
 */
export interface IAIChatWebPartProps { }

/**
 * AI Chat 웹파트 메인 클래스
 * SharePoint Framework의 BaseClientSideWebPart를 상속
 */
export default class AIChatWebPart extends BaseClientSideWebPart<IAIChatWebPartProps> {
  /**
   * 클래스 내부 상태 변수들
   * - _chatService: Azure Function과 통신하는 AI 서비스 인스턴스
   * - _messages: 채팅 메시지 히스토리 (현재는 사용 안함, 향후 확장 가능)
   * - _isInitialized: 초기화 완료 여부 체크 (초기화 전 렌더링 방지)
   */
  private _chatService: AIChatService | undefined;
  private _messages: Array<{ role: string; content: string }> = [];
  private _isInitialized: boolean = false;
  
  /**
   * 웹파트 렌더링 메소드
   * - SharePoint 페이지에 웹파트가 추가될 때 호출됨
   * - 초기화가 완료되지 않았으면 "초기화 중..." 메시지 표시
   * - 초기화가 완료되면 전체 UI HTML 생성 및 이벤트 리스너 연결
   */
  public render(): void {
    if (!this._isInitialized) {
      this.domElement.innerHTML = '<div style="padding: 20px;">초기화 중...</div>';
      return;
    }
    this.domElement.innerHTML = `
      <div class="${styles.aiChat}">
        <div style="padding: 20px; max-width: 800px; margin: 0 auto;">
          <h2 style="margin-bottom: 20px; color: #323130;">🤖 AI 채팅</h2>
          
          <div id="chatMessages" class="chat-messages">
            <div class="welcome-message" style="text-align: center; color: #888; padding: 20px; font-style: italic;">
              🤖 안녕하세요! 무엇을 도와드릴까요?
            </div>
          </div>
          
          <div class="chat-input-container">
            <input 
              type="text" 
              id="messageInput" 
              class="chat-input"
              placeholder="메시지를 입력하세요..."
              onkeypress="if(event.key === 'Enter') this.nextElementSibling.click()"
            />
            <button 
              id="sendButton" 
              class="chat-send-button"
            >
              전송
            </button>
          </div>
        </div>
      </div>`;
    
    this.attachEventListeners();
  }
  
  /**
   * 이벤트 리스너 연결 메소드
   * - 전송 버튼 클릭 이벤트
   * - Enter 키 입력 이벤트 (HTML의 onkeypress로 처리됨)
   * - 비동기로 AI 응답 받아서 화면에 표시
   */
  private attachEventListeners(): void {
    // DOM 요소 가져오기 (버튼, 입력창, 메시지 영역)
    const sendButton = this.domElement.querySelector('#sendButton');
    const messageInput = this.domElement.querySelector('#messageInput') as HTMLInputElement;
    const chatMessages = this.domElement.querySelector('#chatMessages');
    
    // 전송 버튼 클릭 이벤트 핸들러 등록
    sendButton?.addEventListener('click', async () => {
      // 입력창에서 메시지 가져오기 및 공백 제거
      const message = messageInput?.value?.trim();
      if (!message) return;  // 빈 메시지면 처리하지 않음
      
      // 1단계: 사용자 메시지를 화면에 표시
      this.addMessage('user', message);
      
      // 입력창 비우기
      messageInput!.value = '';
      
      // 2단계: 전송 버튼 비활성화 (중복 전송 방지)
      (sendButton as HTMLButtonElement).disabled = true;
      (sendButton as HTMLButtonElement).textContent = '전송 중...';
      
      try {
        // 3단계: AI 서비스가 초기화되었는지 확인
        if (!this._chatService) {
          throw new Error('AI 서비스가 초기화되지 않았습니다.');
        }
        
        // 4단계: Azure Function을 통해 AI 응답 받기
        const response = await this._chatService.sendMessage(message);
        
        // 5단계: AI 응답을 화면에 표시
        this.addMessage('assistant', response);
        
      } catch (error) {
        // 에러 발생 시 에러 메시지를 AI 응답으로 표시
        console.error(error);
        this.addMessage('assistant', '오류가 발생했습니다. 다시 시도해주세요.');
      } finally {
        // 성공/실패 관계없이 항상 버튼 재활성화
        (sendButton as HTMLButtonElement).disabled = false;
        (sendButton as HTMLButtonElement).textContent = '전송';
      }
    });
  }
  
  /**
   * 메시지를 채팅 영역에 추가하는 메소드
   * @param role - 'user' 또는 'assistant' (사용자 또는 AI)
   * @param content - 메시지 내용
   * 
   * 처리 과정:
   * 1. 안내 문구 제거 (첫 메시지일 때만)
   * 2. 메시지 div 생성 및 스타일 적용
   * 3. 시간 정보 추가
   * 4. 채팅 영역에 추가
   * 5. 자동 스크롤 (새 메시지 보이도록)
   */
  private addMessage(role: string, content: string): void {
    // 채팅 메시지 영역 DOM 요소 가져오기
    const chatMessages = this.domElement.querySelector('#chatMessages');
    
    // 첫 메시지를 보낼 때만 안내 문구 제거 (기존 메시지는 유지)
    const welcomeMessage = chatMessages?.querySelector('.welcome-message');
    if (welcomeMessage) {
      welcomeMessage.remove();
    }
    
    // 새 메시지 DOM 요소 생성
    const messageDiv = document.createElement('div');
    messageDiv.className = 'message-item';
    
    // 메시지 스타일 적용 (사용자/AI 구분)
    messageDiv.style.cssText = `
      margin-bottom: 12px;
      padding: 12px 16px;
      border-radius: 12px;
      background: ${role === 'user' ? '#0078d4' : '#f5f5f5'};  // 사용자는 파란색, AI는 회색
      color: ${role === 'user' ? 'white' : '#333'};            // 텍스트 색상 조정
      text-align: ${role === 'user' ? 'right' : 'left'};       // 정렬 방향
      box-shadow: 0 1px 3px rgba(0,0,0,0.1);
      max-width: 75%;
      margin-left: ${role === 'user' ? 'auto' : '0'};         // 사용자 메시지는 오른쪽 정렬
      margin-right: 0;
      word-wrap: break-word;
      position: relative;
      animation: fadeIn 0.3s ease-in;                          // 페이드인 애니메이션
    `;
    
    // 현재 시간 가져오기 (메시지 타임스탬프)
    const now = new Date();
    const timeString = now.toLocaleTimeString('ko-KR', { 
      hour: '2-digit', 
      minute: '2-digit' 
    });
    
    // 메시지 내용 HTML 생성 (누가 보냈는지 + 시간 + 내용)
    messageDiv.innerHTML = `
      <div style="font-size: 11px; opacity: 0.7; margin-bottom: 6px; font-weight: 500;">
        ${role === 'user' ? '나' : 'AI'} • ${timeString}
      </div>
      <div style="line-height: 1.4;">${content}</div>
    `;
    
    // 메시지 DOM을 채팅 영역에 추가
    chatMessages?.appendChild(messageDiv);
    
    // 새 메시지가 보이도록 자동 스크롤 (가장 아래로 이동)
    if (chatMessages) {
      chatMessages.scrollTop = chatMessages.scrollHeight;
    }
  }

  /**
   * 웹파트 데이터 버전 반환
   * SharePoint가 웹파트 업그레이드를 위해 사용
   */
  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  /**
   * 웹파트 초기화 메소드
   * - SharePoint에서 웹파트가 로드될 때 한 번만 실행됨
   * - Azure AD 인증된 HTTP 클라이언트 생성
   * - AI Chat 서비스 인스턴스 생성
   * - 초기화 완료 플래그 설정 후 UI 렌더링
   */
  protected async onInit(): Promise<void> {
    try {
      // Azure AD 인증된 HTTP 클라이언트 가져오기 (Microsoft Graph API ID)
      // '00000003-0000-0000-c000-000000000000'은 Microsoft Graph의 Application ID
      const httpClient = await this.context.aadHttpClientFactory.getClient('00000003-0000-0000-c000-000000000000');
      
      // AI Chat 서비스 인스턴스 생성 (Azure Function과 통신)
      this._chatService = new AIChatService(httpClient);
      
      // 초기화 완료 플래그 설정
      this._isInitialized = true;
      
      // UI 렌더링 시작
      this.render();
    } catch (error) {
      // 초기화 실패 시에도 UI는 표시 (에러 로그만 남김)
      console.error('초기화 오류:', error);
      this._isInitialized = true;
      this.render();
    }
    return Promise.resolve();
  }
}

