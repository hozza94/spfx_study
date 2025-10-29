# AI Chat WebPart for SharePoint

Azure OpenAI와 연결된 AI 채팅 웹파트입니다. SharePoint 페이지에서 실시간 AI 채팅을 제공합니다.

## 🚀 주요 기능

- **실시간 AI 채팅**: Azure OpenAI와 연결된 채팅 인터페이스
- **한국어 페르소나**: 모든 질문에 한국어로 답변
- **반응형 UI**: 모바일 친화적인 채팅 인터페이스
- **Azure Function 연동**: 안전한 API 프록시를 통한 AI 서비스 호출

## 📁 프로젝트 구조

```
my-ai-chat-webpart/
├── src/webparts/aiChat/          # AI 채팅 웹파트 소스코드
│   ├── AIChatWebPart.ts         # 메인 웹파트 클래스
│   ├── AIChatService.ts         # AI 서비스 클래스
│   ├── AIChatWebPart.css        # 스타일시트
│   └── loc/                     # 다국어 리소스
├── azure-function-example/       # Azure Function 코드
│   ├── index-azure-openai.js    # Azure OpenAI 연결 함수
│   └── function.json            # Function 설정
├── config/                       # SPFx 설정 파일들
└── sharepoint/solution/          # 배포 패키지
```

## 🛠️ 설치 및 실행

### 1. 의존성 설치
```bash
npm install
```

### 2. 개발 서버 실행
```bash
npm run serve
```

### 3. 프로덕션 빌드
```bash
npm run build
gulp package-solution --ship
```

## 🔧 Azure Function 설정

### 환경 변수 설정
Azure Function App의 Application Settings에 다음을 추가:

- `AZURE_OPENAI_ENDPOINT`: Azure OpenAI 엔드포인트 URL
- `AZURE_OPENAI_API_KEY`: Azure OpenAI API 키
- `AZURE_OPENAI_DEPLOYMENT_NAME`: 배포된 모델 이름

### CORS 설정
Azure Portal → Function App → CORS에서 다음 도메인 추가:
- `https://your-sharepoint-domain.sharepoint.com`

## 📦 배포

1. `sharepoint/solution/spfx-hack.sppkg` 파일을 SharePoint App Catalog에 업로드
2. SharePoint 사이트에서 웹파트 추가
3. Azure Function URL을 웹파트 설정에 입력

## 🎯 사용법

1. SharePoint 페이지 편집 모드에서 "+" 버튼 클릭
2. "AI Chat" 웹파트 검색 후 추가
3. 채팅 인터페이스에서 메시지 입력 및 전송

## 🔒 보안

- Azure Function을 통한 안전한 API 호출
- SharePoint 인증과 연동된 HTTP 클라이언트 사용
- CORS 정책을 통한 도메인 제한

## 📝 라이선스

MIT License

## 🤝 기여

이슈나 개선사항이 있으면 언제든지 제보해주세요!