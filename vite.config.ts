import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { IncomingMessage, ServerResponse } from 'node:http';
import { defineConfig, type Plugin } from 'vite';
import react from '@vitejs/plugin-react';
import tailwindcss from '@tailwindcss/vite';

/**
 * Resolves office-addin-dev-certs HTTPS certificates if already installed
 * (`~/.office-addin-dev-certs/`). Falls back to HTTP if certs are not generated yet
 * so `vite build` and non-SSL local previews still succeed cleanly.
 */
function getOfficeDevCerts(): { key: Buffer; cert: Buffer } | undefined {
  const certDir = path.join(os.homedir(), '.office-addin-dev-certs');
  const keyPath = path.join(certDir, 'localhost.key');
  const certPath = path.join(certDir, 'localhost.crt');
  if (fs.existsSync(keyPath) && fs.existsSync(certPath)) {
    return {
      key: fs.readFileSync(keyPath),
      cert: fs.readFileSync(certPath),
    };
  }
  return undefined;
}

const PROXY_TARGETS: Record<string, string> = {
  '/__proxy/gemini': 'https://generativelanguage.googleapis.com',
  '/__proxy/openrouter': 'https://openrouter.ai',
  '/__proxy/anthropic': 'https://api.anthropic.com',
  '/__proxy/openai': 'https://api.openai.com',
};

/**
 * Optional local CORS-bypass proxy middleware active only in Vite dev server.
 * Direct browser fetch is used by default; this is available if an environment
 * blocks direct cross-origin requests from the Office task pane.
 */
function localLlmProxyPlugin(): Plugin {
  return {
    name: 'local-llm-proxy',
    configureServer(server) {
      server.middlewares.use(async (req: IncomingMessage, res: ServerResponse, next) => {
        const reqUrl = req.url ?? '';
        const prefix = Object.keys(PROXY_TARGETS).find((key) => reqUrl.startsWith(key));
        if (!prefix) {
          next();
          return;
        }

        const targetBase = PROXY_TARGETS[prefix];
        const upstreamPath = reqUrl.slice(prefix.length) || '/';
        const upstreamUrl = `${targetBase}${upstreamPath}`;

        try {
          const chunks: Buffer[] = [];
          for await (const chunk of req) {
            chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk));
          }
          const body = chunks.length > 0 ? Buffer.concat(chunks) : undefined;

          const forwardHeaders = new Headers();
          for (const [headerName, headerValue] of Object.entries(req.headers)) {
            if (!headerValue) continue;
            const lower = headerName.toLowerCase();
            if (
              lower === 'host' ||
              lower === 'origin' ||
              lower === 'referer' ||
              lower === 'content-length' ||
              lower === 'connection'
            ) {
              continue;
            }
            forwardHeaders.set(
              headerName,
              Array.isArray(headerValue) ? headerValue.join(', ') : headerValue
            );
          }

          const upstreamResponse = await fetch(upstreamUrl, {
            method: req.method ?? 'POST',
            headers: forwardHeaders,
            body: req.method === 'GET' || req.method === 'HEAD' ? undefined : body,
          });

          res.statusCode = upstreamResponse.status;
          const contentType = upstreamResponse.headers.get('content-type');
          if (contentType) {
            res.setHeader('Content-Type', contentType);
          }
          const responseBuffer = Buffer.from(await upstreamResponse.arrayBuffer());
          res.end(responseBuffer);
        } catch (error) {
          res.statusCode = 502;
          res.setHeader('Content-Type', 'application/json');
          res.end(
            JSON.stringify({
              error: {
                message: error instanceof Error ? error.message : 'Local proxy request failed',
              },
            })
          );
        }
      });
    },
  };
}

export default defineConfig({
  base: './',
  plugins: [react(), tailwindcss(), localLlmProxyPlugin()],
  server: {
    port: 3000,
    strictPort: true,
    https: getOfficeDevCerts(),
    cors: true,
  },
  preview: {
    port: 3000,
    strictPort: true,
    https: getOfficeDevCerts(),
  },
  build: {
    outDir: 'dist',
    sourcemap: true,
    target: 'es2022',
  },
});
