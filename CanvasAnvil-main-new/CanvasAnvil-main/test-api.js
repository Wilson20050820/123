const http = require('http');

const data = JSON.stringify({
    kind: "chat",
    model: "gpt-4o-mini",
    messages: [{ role: "user", content: "hello" }],
    aiConfig: { textChannel: "openai", openaiApiKey: "sk-xxx" }
});

const options = {
    hostname: 'localhost',
    port: 8080,
    path: '/api/ppt-ai',
    method: 'POST',
    headers: {
        'Content-Type': 'application/json',
        'Content-Length': Buffer.byteLength(data)
    }
};

const req = http.request(options, (res) => {
    console.log(`Status: ${res.statusCode}`);
    console.log('Headers:', JSON.stringify(res.headers));
    
    let body = '';
    res.on('data', (chunk) => {
        body += chunk;
    });
    
    res.on('end', () => {
        console.log('Body:', body);
    });
});

req.on('error', (e) => {
    console.error(`Error: ${e.message}`);
});

req.write(data);
req.end();
