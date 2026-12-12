/**
 * One run of the renderer against a workbook: replay a saved program as a fake stream (no model
 * call), or stream a live answer from the local server's /api/chat (OpenUI Gateway behind it).
 * Shared by the Excel task pane and the browser preview.
 */
import type { ActionEvent, OpenUIError } from "@openuidev/lang-core";
import type { ToolProviderInput } from "@openuidev/lang-core/runtime";
import { SheetRenderer } from "../render/renderer";
import type { SheetOp, WorkbookPort } from "../sheet/types";

export type Status = "idle" | "streaming" | "done" | "error";

export interface SessionEvents {
  onStatus?(status: Status, detail?: string): void;
  onAction?(event: ActionEvent): void;
  onErrors?(errors: OpenUIError[]): void;
  /** The program text received so far. */
  onSource?(text: string): void;
  onApplied?(info: { ops: SheetOp[]; batch: number }): void;
}

export interface ReplayOptions {
  /** Average characters per chunk (a model token is about 4 characters). */
  chunkSize?: number;
  /** Delay between chunks in milliseconds. */
  delayMs?: number;
}

interface ChatMessage {
  role: "user" | "assistant";
  content: string;
}

/** Chunk lengths vary a little, like a real stream; the same program always splits the same way. */
export function chunk(text: string, size = 24): string[] {
  const out: string[] = [];
  const pattern = [0.6, 1.3, 0.9, 1.6, 0.7, 1.1, 0.5, 1.4];
  for (let i = 0, k = 0; i < text.length; k++) {
    const n = Math.max(1, Math.round(size * pattern[k % pattern.length]));
    out.push(text.slice(i, i + n));
    i += n;
  }
  return out;
}

export class Session {
  renderer: SheetRenderer | null = null;
  private run = 0;
  private history: ChatMessage[] = [];

  constructor(
    private readonly port: WorkbookPort,
    private readonly events: SessionEvents = {},
    private readonly toolProvider?: ToolProviderInput,
  ) {}

  /** A new renderer (new runtime, new state) that redraws the sheets from scratch. */
  private fresh(): SheetRenderer {
    this.renderer?.dispose();
    this.renderer = new SheetRenderer({
      port: this.port,
      toolProvider: this.toolProvider,
      onAction: (e) => this.events.onAction?.(e),
      onError: (e) => this.events.onErrors?.(e),
      onApplied: (info) => this.events.onApplied?.(info),
    });
    this.events.onErrors?.([]);
    return this.renderer;
  }

  stop(): void {
    this.run++;
  }

  /** Stream a saved program into the sheet. */
  async replay(program: string, options: ReplayOptions = {}): Promise<void> {
    const run = ++this.run;
    const renderer = this.fresh();
    this.history = [];
    this.events.onStatus?.("streaming", "Replaying a saved answer");
    let text = "";
    for (const piece of chunk(program, options.chunkSize ?? 24)) {
      if (run !== this.run) return this.events.onStatus?.("idle", "Stopped");
      text += piece;
      renderer.update(text, true);
      this.events.onSource?.(text);
      await new Promise((r) => setTimeout(r, options.delayMs ?? 45));
    }
    renderer.update(text, false);
    await renderer.settled();
    this.events.onStatus?.("done", `${text.length} characters, ${renderer.batches} sheet batches`);
  }

  /** Ask the model (through the local server) and stream its answer into the sheet. */
  async live(prompt: string): Promise<void> {
    const run = ++this.run;
    const renderer = this.fresh();
    this.history.push({ role: "user", content: prompt });
    this.events.onStatus?.("streaming", "Waiting for the model");
    let text = "";
    try {
      const res = await fetch("/api/chat", {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify({ messages: this.history }),
      });
      if (!res.ok || !res.body) {
        const body = (await res.json().catch(() => null)) as { error?: { message?: string } } | null;
        throw new Error(body?.error?.message ?? `The server answered ${res.status}`);
      }
      const reader = res.body.getReader();
      const decoder = new TextDecoder();
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        if (run !== this.run) {
          await reader.cancel();
          return this.events.onStatus?.("idle", "Stopped");
        }
        text += decoder.decode(value, { stream: true });
        // The server ends a failed stream with one marker line carrying Gateway's message.
        const failed = /\n?\u0000error:(.*)$/s.exec(text);
        if (failed) {
          text = text.slice(0, failed.index);
          throw new Error(failed[1]);
        }
        renderer.update(text, true);
        this.events.onSource?.(text);
        this.events.onStatus?.("streaming", "Streaming the answer");
      }
      renderer.update(text, false);
      await renderer.settled();
      this.history.push({ role: "assistant", content: text });
      this.events.onStatus?.("done", `${text.length} characters, ${renderer.batches} sheet batches`);
    } catch (error) {
      if (text) renderer.update(text, false);
      this.events.onStatus?.("error", error instanceof Error ? error.message : String(error));
    }
  }

  /** Send a button's @ToAssistant event to the model as the next turn. */
  async followUp(event: ActionEvent): Promise<void> {
    const state = event.formState ? `\n\nForm state: ${JSON.stringify(event.formState)}` : "";
    const context = (event.params as { context?: unknown } | undefined)?.context;
    await this.live(`${event.humanFriendlyMessage}${context ? `\n\nContext: ${JSON.stringify(context)}` : ""}${state}`);
  }

  get canFollowUp(): boolean {
    return this.history.length > 0;
  }
}
