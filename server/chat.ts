/**
 * Live mode: a Vite dev-server plugin that answers POST /api/chat by streaming a chat completion
 * from OpenUI Gateway (OpenAI-compatible) as plain text.
 *
 * The key is THESYS_API_KEY, from the environment or from a gitignored .env in this folder
 * (OPENUI_EXCEL_ENV may point at another env file). It stays in this server process: it is never
 * sent to the browser, logged, or written anywhere.
 *
 * A small per-day counter in .scratch/ caps real model calls (OPENUI_EXCEL_DAILY_LIMIT, default 5).
 */
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import type { IncomingMessage, ServerResponse } from "node:http";
import { dirname, resolve } from "node:path";
import { parse } from "dotenv";
import type { Plugin, ViteDevServer } from "vite";

const GATEWAY = "https://api.thesys.dev/v1/chat/completions";
const MODEL = "google/gemini-4-hydrogen-free";
const DAILY_LIMIT = Number(process.env.OPENUI_EXCEL_DAILY_LIMIT ?? 5);
const COUNTER = resolve(process.cwd(), ".scratch/live-calls.json");

function readKey(root: string): string | null {
  if (process.env.THESYS_API_KEY) return process.env.THESYS_API_KEY;
  const path = process.env.OPENUI_EXCEL_ENV ?? resolve(root, ".env");
  if (!existsSync(path)) return null;
  return parse(readFileSync(path)).THESYS_API_KEY || null;
}

function takeCall(): boolean {
  const today = new Date().toISOString().slice(0, 10);
  let state = { day: today, count: 0 };
  try {
    const saved = JSON.parse(readFileSync(COUNTER, "utf8")) as typeof state;
    if (saved.day === today) state = saved;
  } catch {
    // first call today
  }
  if (state.count >= DAILY_LIMIT) return false;
  state.count++;
  mkdirSync(dirname(COUNTER), { recursive: true });
  writeFileSync(COUNTER, JSON.stringify(state));
  return true;
}

function json(res: ServerResponse, status: number, body: unknown) {
  res.statusCode = status;
  res.setHeader("content-type", "application/json");
  res.end(JSON.stringify(body));
}

async function body(req: IncomingMessage): Promise<unknown> {
  const parts: Buffer[] = [];
  for await (const part of req) parts.push(part as Buffer);
  return JSON.parse(Buffer.concat(parts).toString("utf8") || "{}");
}

export function chatPlugin(): Plugin {
  let key: string | null = null;
  let server: ViteDevServer;
  return {
    name: "openui-excel-chat",
    configureServer(s) {
      server = s;
      key = readKey(s.config.root);
      s.middlewares.use("/api/status", (_req, res) => json(res, 200, { live: !!key, model: MODEL }));
      s.middlewares.use("/api/chat", (req, res) => void handle(req, res));
    },
  };

  async function handle(req: IncomingMessage, res: ServerResponse) {
    if (req.method !== "POST") return json(res, 405, { error: { message: "POST only" } });
    if (!key) return json(res, 503, { error: { message: "Live mode is off: set THESYS_API_KEY (see .env.example)." } });
    const { messages, edit } = (await body(req)) as { messages?: { role: string; content: string }[]; edit?: boolean };
    if (!Array.isArray(messages) || !messages.length) return json(res, 400, { error: { message: "messages is required" } });
    if (!takeCall()) return json(res, 429, { error: { message: `Daily limit of ${DAILY_LIMIT} live model calls reached. Use replay.` } });

    const { systemPrompt } = (await server.ssrLoadModule("/server/prompt.ts")) as typeof import("./prompt");
    const upstream = await fetch(GATEWAY, {
      method: "POST",
      headers: { "content-type": "application/json", authorization: `Bearer ${key}` },
      body: JSON.stringify({
        model: MODEL,
        stream: true,
        messages: [{ role: "system", content: systemPrompt({ edit: !!edit }) }, ...messages.slice(-8)],
      }),
    }).catch((e: Error) => e);

    if (upstream instanceof Error) return json(res, 502, { error: { message: upstream.message } });
    if (!upstream.ok || !upstream.body) {
      // Gateway's own error message, as-is (it never contains the key).
      const text = await upstream.text();
      let message = text;
      try {
        const parsed = JSON.parse(text) as { error?: { message?: string } | string; message?: string };
        message = (typeof parsed.error === "string" ? parsed.error : parsed.error?.message) ?? parsed.message ?? text;
      } catch {
        // not JSON
      }
      return json(res, upstream.status, { error: { message: message || `Gateway answered ${upstream.status}` } });
    }

    res.statusCode = 200;
    res.setHeader("content-type", "text/plain; charset=utf-8");
    res.setHeader("cache-control", "no-cache");
    const reader = upstream.body.getReader();
    const decoder = new TextDecoder();
    let buffer = "";
    try {
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        buffer += decoder.decode(value, { stream: true });
        const lines = buffer.split("\n");
        buffer = lines.pop() ?? "";
        for (const line of lines) {
          const data = line.replace(/^data:\s*/, "").trim();
          if (!line.startsWith("data:") || !data || data === "[DONE]") continue;
          const event = JSON.parse(data) as { choices?: { delta?: { content?: string } }[]; error?: { message?: string } };
          if (event.error) throw new Error(event.error.message ?? "Gateway stream error");
          const piece = event.choices?.[0]?.delta?.content;
          if (piece) res.write(piece);
        }
      }
    } catch (error) {
      res.write(`\n\u0000error:${error instanceof Error ? error.message : String(error)}`);
    }
    res.end();
  }
}
