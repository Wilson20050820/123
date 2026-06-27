import { fetch } from 'node-fetch';

const data = {
    kind: "chat",
    model: "gpt-4o-mini",
    messages: [{ role: "user", content: "hello" }],
    aiConfig: { textChannel: "openai", openaiApiKey: "sk-xxx" }
};

try {
    const response = await fetch('http://localhost:8080/api/ppt-ai', {
        method: 'POST',
        headers: {
            'Content-Type': 'application/json',
        },
        body: JSON.stringify(data),
    });
    
    console.log(`Status: ${response.status}`);
    console.log('Headers:', JSON.stringify(Object.fromEntries(response.headers)));
    const body = await response.text();
    console.log('Body:', body);
} catch (error) {
    console.error(`Error: ${error.message}`);
}
