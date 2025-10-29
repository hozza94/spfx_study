module.exports = async function (context, req) {
    const https = require('https');
    
    context.log('AI Chat Function received request (Azure OpenAI)');
    
    // CORS 설정 헤더
    const corsHeaders = {
        'Access-Control-Allow-Origin': 'https://mavenkr.sharepoint.com',
        'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
        'Access-Control-Allow-Headers': 'Content-Type',
        'Access-Control-Allow-Credentials': 'true'
    };
    
    // OPTIONS 요청 처리 (CORS preflight)
    if (req.method === 'OPTIONS') {
        context.res = {
            status: 200,
            headers: corsHeaders,
            body: ''
        };
        return;
    }
    
    try {
        if (!req.body || !req.body.messages) {
            context.res = {
                status: 400,
                headers: corsHeaders,
                body: { error: 'Messages are required' }
            };
            return;
        }
        
        // Azure OpenAI 설정 (환경 변수에서 가져오기)
        const azureOpenAIEndpoint = process.env.AZURE_OPENAI_ENDPOINT;
        const apiKey = process.env.AZURE_OPENAI_API_KEY;
        const deploymentName = process.env.AZURE_OPENAI_DEPLOYMENT_NAME;
        
        if (!azureOpenAIEndpoint || !apiKey || !deploymentName) {
            context.res = {
                status: 500,
                headers: corsHeaders,
                body: { error: 'Azure OpenAI not configured. Please set AZURE_OPENAI_ENDPOINT, AZURE_OPENAI_API_KEY, and AZURE_OPENAI_DEPLOYMENT_NAME in Function App Settings.' }
            };
            return;
        }
        
        // Azure OpenAI API 엔드포인트
        // 예: https://your-resource.openai.azure.com/openai/deployments/your-deployment/chat/completions?api-version=2024-02-15-preview
        const url = new URL(`/openai/deployments/${deploymentName}/chat/completions?api-version=2024-02-15-preview`, azureOpenAIEndpoint);
        
        // 시스템 메시지 추가 (한국어 페르소나)
        const systemMessage = {
            role: 'system',
            content: '당신은 한국어로만 답변하는 AI 어시스턴트입니다. 사용자가 어떤 언어로 질문하든 항상 한국어로만 답변해야 합니다. 영어, 중국어, 일본어 등 다른 언어로 절대 답변하지 마세요. 모든 응답은 한국어로 작성하세요.'
        };

        // 메시지 데이터 정리 및 검증 (한국어 지원)
        const cleanedMessages = req.body.messages.map(msg => {
            const content = String(msg.content || '')
                .replace(/[\r\n\t]/g, ' ')
                .trim();
            
            return {
                role: msg.role || 'user',
                content: content
            };
        }).filter(msg => msg.content.length > 0);

        // 시스템 메시지를 맨 앞에 추가
        const messagesWithSystem = [systemMessage, ...cleanedMessages];

        // JSON 데이터 생성 및 검증
        const requestData = {
            model: deploymentName,
            messages: messagesWithSystem,
            max_tokens: 1000,
            temperature: 0.7
        };

        let data;
        try {
            data = JSON.stringify(requestData);
            context.log(`Cleaned messages: ${JSON.stringify(cleanedMessages)}`);
            context.log(`System message: ${JSON.stringify(systemMessage)}`);
            context.log(`Messages with system: ${JSON.stringify(messagesWithSystem)}`);
            context.log(`Request data length: ${data.length}`);
        } catch (jsonError) {
            context.log('JSON stringify error:', jsonError);
            throw new Error('Invalid message data format');
        }
        
        const options = {
            hostname: url.hostname,
            port: 443,
            path: url.pathname + url.search,
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'api-key': apiKey  // Azure OpenAI는 api-key 사용
            }
        };
        
        context.log(`Calling Azure OpenAI: ${url.href}`);
        context.log(`Request data length: ${data.length}`);
        
        // Promise로 감싸서 비동기 호출
        const response = await new Promise((resolve, reject) => {
            const request = https.request(options, (res) => {
                let body = '';
                res.on('data', (chunk) => body += chunk);
                res.on('end', () => {
                    try {
                        context.log(`Azure OpenAI response status: ${res.statusCode}`);
                        context.log(`Azure OpenAI response body: ${body}`);
                        
                        if (res.statusCode === 200) {
                            const parsedBody = JSON.parse(body);
                            resolve(parsedBody);
                        } else {
                            context.log('Azure OpenAI Error:', body);
                            reject(new Error(`Azure OpenAI returned status ${res.statusCode}: ${body}`));
                        }
                    } catch (parseError) {
                        context.log('JSON parse error:', parseError);
                        context.log('Raw response body:', body);
                        reject(new Error(`Failed to parse Azure OpenAI response: ${parseError.message}`));
                    }
                });
            });
            
            request.on('error', (error) => {
                context.log('Request Error:', error);
                reject(error);
            });
            
            request.write(data);
            request.end();
        });
        
        context.res = {
            status: 200,
            headers: {
                'Content-Type': 'application/json',
                ...corsHeaders
            },
            body: response
        };
        
    } catch (error) {
        context.log('Error in function:', error);
        context.res = {
            status: 500,
            headers: corsHeaders,
            body: { error: error.message }
        };
    }
};

