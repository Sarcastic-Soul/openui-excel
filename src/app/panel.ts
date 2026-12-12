/**
 * The task pane: pick a saved answer and replay it, or ask the model (when the local server has
 * a key). Shows status, the actions buttons fire, problems, and the program as it arrives.
 * Used as-is inside Excel and beside the preview grid.
 */
import type { ActionEvent, OpenUIError } from "@openuidev/lang-core";
import paperPlane from "@phosphor-icons/core/assets/regular/paper-plane-right.svg?raw";
import play from "@phosphor-icons/core/assets/regular/play.svg?raw";
import stop from "@phosphor-icons/core/assets/regular/stop.svg?raw";
import { Session, type Status } from "./session";
import type { WorkbookPort } from "../sheet/types";
import type { ToolProviderInput } from "@openuidev/lang-core/runtime";

export interface Program {
  id: string;
  title: string;
  source: string;
}

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

export interface PanelOptions {
  port: WorkbookPort;
  programs: Program[];
  toolProvider?: ToolProviderInput;
  /** Start replaying this program id right away (?replay=...). */
  autoplay?: string;
  speed?: { chunkSize: number; delayMs: number };
}

export function mountPanel(root: HTMLElement, options: PanelOptions): Session {
  root.classList.add("pane");
  root.innerHTML = `
    <header class="pane-head">
      <div class="pane-title">OpenUI <span>for Excel</span></div>
      <div class="status" data-testid="status" data-status="idle"><i></i><span>Idle</span></div>
    </header>
    <section>
      <h2>Replay a saved answer</h2>
      <p class="hint">Streams a stored OpenUI Lang answer into the sheet in small chunks. No model call.</p>
      <div class="row">
        <select data-testid="program">${options.programs.map((p) => `<option value="${p.id}">${esc(p.title)}</option>`).join("")}</select>
      </div>
      <div class="row">
        <button class="primary" data-testid="replay">${play}<span>Replay</span></button>
        <button data-testid="stop">${stop}<span>Stop</span></button>
        <label class="speed">Speed <select data-testid="speed"><option value="slow">slow</option><option value="normal" selected>normal</option><option value="fast">fast</option></select></label>
      </div>
    </section>
    <section class="live">
      <h2>Ask the model</h2>
      <p class="hint" data-testid="live-hint">Checking the local server…</p>
      <textarea data-testid="prompt" rows="3" placeholder="A loan calculator with amount, rate and years as inputs, a yearly balance chart and a payment table"></textarea>
      <div class="row"><button class="primary" data-testid="ask" disabled>${paperPlane}<span>Generate</span></button></div>
    </section>
    <section>
      <h2>Actions <span class="count" data-testid="event-count">0</span></h2>
      <ol class="events" data-testid="events"><li class="empty">Click a button cell in the sheet. Its action shows here.</li></ol>
    </section>
    <section>
      <h2>Problems <span class="count" data-testid="error-count">0</span></h2>
      <ul class="errors" data-testid="errors"><li class="empty">None.</li></ul>
    </section>
    <section>
      <details><summary>Program <span class="count" data-testid="source-count">0 chars</span></summary><pre data-testid="source"></pre></details>
    </section>
    <footer class="pane-foot" data-testid="stats">No batches yet</footer>`;

  const $ = <T extends HTMLElement>(id: string) => root.querySelector<T>(`[data-testid="${id}"]`)!;
  const status = $("status");
  const events = $("events");
  let eventCount = 0;
  let batches = 0;
  let ops = 0;

  const setStatus = (s: Status, detail?: string) => {
    status.dataset.status = s;
    status.querySelector("span")!.textContent = { idle: "Idle", streaming: "Streaming", done: "Done", error: "Error" }[s];
    status.title = detail ?? "";
    if (s === "error" && detail) showError(detail);
    if (s === "done" || s === "error" || s === "idle") ($("ask") as HTMLButtonElement).disabled = !liveReady;
  };

  const showError = (message: string) => {
    const list = $("errors");
    list.innerHTML = `<li><b>request</b> ${esc(message)}</li>`;
    $("error-count").textContent = "1";
  };

  const session = new Session(
    options.port,
    {
      onStatus: setStatus,
      onAction: (e: ActionEvent) => {
        eventCount++;
        if (eventCount === 1) events.innerHTML = "";
        const li = document.createElement("li");
        const detail = e.type === "open_url" ? String((e.params as { url?: string })?.url ?? "") : e.humanFriendlyMessage;
        li.innerHTML = `<b>${esc(e.type)}</b> <span>${esc(detail ?? "")}</span>${e.formName ? ` <em>form ${esc(e.formName)}</em>` : ""}`;
        if (e.type === "open_url") window.open(String((e.params as { url?: string })?.url ?? ""), "_blank", "noopener");
        if (e.type === "continue_conversation" && session.canFollowUp && liveReady) {
          const b = document.createElement("button");
          b.textContent = "Send to model";
          b.addEventListener("click", () => void session.followUp(e));
          li.append(b);
        }
        events.prepend(li);
        $("event-count").textContent = String(eventCount);
      },
      onErrors: (errors: OpenUIError[]) => {
        $("error-count").textContent = String(errors.length);
        $("errors").innerHTML = errors.length
          ? errors.map((e) => `<li><b>${esc(e.code)}</b> ${esc(e.statementId ? `${e.statementId}: ` : "")}${esc(e.message)}</li>`).join("")
          : `<li class="empty">None.</li>`;
      },
      onSource: (text) => {
        $("source").textContent = text;
        $("source-count").textContent = `${text.length} chars`;
      },
      onApplied: (info) => {
        batches = info.batch;
        ops += info.ops.length;
        $("stats").textContent = `${batches} batches · ${ops} sheet ops`;
      },
    },
    options.toolProvider,
  );

  const speeds = { slow: { chunkSize: 14, delayMs: 90 }, normal: { chunkSize: 24, delayMs: 45 }, fast: { chunkSize: 60, delayMs: 15 } };
  const replay = (id?: string) => {
    const program = options.programs.find((p) => p.id === (id ?? ($("program") as HTMLSelectElement).value));
    if (!program) return;
    if (id) ($("program") as HTMLSelectElement).value = id;
    eventCount = 0;
    batches = 0;
    ops = 0;
    events.innerHTML = `<li class="empty">Click a button cell in the sheet. Its action shows here.</li>`;
    $("event-count").textContent = "0";
    const speed = options.speed ?? speeds[($("speed") as HTMLSelectElement).value as keyof typeof speeds];
    void session.replay(program.source, speed);
  };
  $("replay").addEventListener("click", () => replay());
  $("stop").addEventListener("click", () => session.stop());

  let liveReady = false;
  void fetch("/api/status")
    .then((r) => r.json())
    .then((s: { live: boolean; model?: string }) => {
      liveReady = s.live;
      $("live-hint").textContent = s.live
        ? `Streams from ${s.model} through OpenUI Gateway. Each Generate is one model call.`
        : "Live mode is off: the local server has no THESYS_API_KEY. Replay still works.";
      ($("ask") as HTMLButtonElement).disabled = !s.live;
    })
    .catch(() => {
      $("live-hint").textContent = "No local server: live mode is off. Replay still works.";
    });
  $("ask").addEventListener("click", () => {
    const prompt = ($("prompt") as HTMLTextAreaElement).value.trim();
    if (!prompt || !liveReady) return;
    ($("ask") as HTMLButtonElement).disabled = true;
    void session.live(prompt);
  });

  if (options.autoplay) replay(options.autoplay);
  return session;
}
