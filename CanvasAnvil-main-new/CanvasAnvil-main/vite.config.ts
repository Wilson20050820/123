import { defineConfig } from 'vite'
import type { IncomingMessage, ServerResponse } from "node:http";
import type { Connect, Plugin } from "vite";
import react from '@vitejs/plugin-react'
import tsconfigPaths from "vite-tsconfig-paths";
import { GET as getConfig } from "./api/routes/config";
import { POST as postVerifyAccessCode } from "./api/routes/verify-access-code";
import { POST as postLogFeedback } from "./api/routes/log-feedback";
import { POST as postLogSave } from "./api/routes/log-save";
import { POST as postLogFileParser } from "./api/routes/log-file-parser";
import { POST as postThirdPartyParser } from "./api/routes/third-party-parser";
import { POST as postChat } from "./api/routes/chat";
import { POST as postPptAi } from "./api/routes/ppt-ai";
import { createProxyMiddleware } from "http-proxy-middleware";

type RouteHandler = (request: Request) => Promise<Response>;

const API_ROUTES: Record<string, RouteHandler> = {
  "GET /api/config": async () => getConfig(),
  "POST /api/verify-access-code": postVerifyAccessCode,
  "POST /api/log-feedback": postLogFeedback,
  "POST /api/log-save": postLogSave,
  "POST /api/log-file-parser": postLogFileParser,
  "POST /api/third-party-parser": postThirdPartyParser,
  "POST /api/chat": postChat,
  "POST /api/ppt-ai": postPptAi,
};

async function toWebRequest(req: IncomingMessage): Promise<Request> {
  const origin = `http://${req.headers.host || "localhost"}`;
  const url = new URL(req.url || "/", origin);
  const headers = new Headers();

  for (const [key, value] of Object.entries(req.headers)) {
    if (Array.isArray(value)) {
      for (const item of value) headers.append(key, item);
    } else if (typeof value === "string") {
      headers.set(key, value);
    }
  }

  const method = (req.method || "GET").toUpperCase();
  if (method === "GET" || method === "HEAD") {
    return new Request(url.toString(), { method, headers });
  }

  // Use promisified approach to read body
  const bodyBuffer = await new Promise<Buffer>((resolve) => {
    const chunks: Buffer[] = [];
    req.on("data", (chunk) => {
      chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk));
    });
    req.on("end", () => {
      resolve(chunks.length > 0 ? Buffer.concat(chunks) : Buffer.from(""));
    });
    req.on("error", () => {
      resolve(Buffer.from(""));
    });
  });

  console.log(`[Vite API] Request body length: ${bodyBuffer.length}, content: ${bodyBuffer.toString()}`);

  return new Request(url.toString(), {
    method,
    headers,
    body: bodyBuffer.length > 0 ? bodyBuffer : undefined,
  });
}

async function sendWebResponse(webResponse: Response, res: ServerResponse) {
  res.statusCode = webResponse.status;
  webResponse.headers.forEach((value, key) => {
    if (key.toLowerCase() === "transfer-encoding") return;
    res.setHeader(key, value);
  });

  if (!webResponse.body) {
    res.end();
    return;
  }

  const reader = webResponse.body.getReader();
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    if (value) res.write(Buffer.from(value));
  }
  res.end();
}

function createLocalApiPlugin(): Plugin {
  const attachApiMiddleware = (middlewares: Connect.ServerStack) => {
    middlewares.use(async (req, res, next) => {
      const method = (req.method || "GET").toUpperCase();
      const pathname = new URL(req.url || "/", "http://localhost").pathname;
      const routeKey = `${method} ${pathname}`;
      console.log(`[Vite API] Incoming request: ${routeKey}`);
      const handler = API_ROUTES[routeKey];
      console.log(`[Vite API] Handler found: ${!!handler}`);

      if (!handler) {
        next();
        return;
      }

      try {
        const request = await toWebRequest(req);
        // Read request body for debugging
        const bodyText = await request.text();
        console.log(`[Vite API] Handling request: ${routeKey}`);
        console.log(`[Vite API] Request body: ${bodyText.length > 1000 ? bodyText.substring(0, 1000) + "..." : bodyText}`);
        // Recreate request with body
        const requestWithBody = new Request(request.url, {
          method: request.method,
          headers: request.headers,
          body: bodyText,
        });
        const response = await handler(requestWithBody);
        console.log(`[Vite API] Request handled successfully: ${routeKey}`);
        await sendWebResponse(response, res);
      } catch (error) {
        const message =
          error instanceof Error ? error.message : "Internal Server Error";
        console.error(`[Vite API] Error handling ${routeKey}:`, error);
        res.statusCode = 500;
        res.setHeader("content-type", "application/json; charset=utf-8");
        res.end(JSON.stringify({ error: message }));
      }
    });
  };

  return {
    name: "local-api-routes",
    configureServer(server) {
      attachApiMiddleware(server.middlewares);
    },
    configurePreviewServer(server) {
      attachApiMiddleware(server.middlewares);
    },
  };
}

function createPptistLabProxyPlugin(): Plugin {
  const attachProxy = (middlewares: Connect.ServerStack) => {
    const proxy = createProxyMiddleware({
      target: "http://127.0.0.1:8003",
      changeOrigin: true,
      ws: true,
      pathRewrite: {
        '^/pptist-lab': '',
      },
      cookiePathRewrite: {
        '*': '/pptist-lab/',
      },
    });
    middlewares.use('/pptist-lab', proxy);
  };

  return {
    name: "pptist-lab-proxy",
    configureServer(server) {
      attachProxy(server.middlewares);
    },
    configurePreviewServer(server) {
      attachProxy(server.middlewares);
    },
  };
}

// https://vite.dev/config/
export default defineConfig({
  server: {
    host: "0.0.0.0",
    port: 8002,
  },
  preview: {
    host: "0.0.0.0",
    port: 8002,
  },
  optimizeDeps: {
    entries: ["index.html"],
  },
  build: {
    sourcemap: 'hidden',
  },
  plugins: [
    createLocalApiPlugin(),
    createPptistLabProxyPlugin(),
    react(),
    tsconfigPaths()
  ],
})
