import { spawn } from "node:child_process";
import path from "node:path";
import {
  type AssistantMessage,
  type AssistantMessageEventStream,
  createAssistantMessageEventStream,
  type Model,
  type SimpleStreamOptions,
  type TranscriptContext,
} from "@earendil-works/pi-ai";
import type { ExtensionAPI } from "@earendil-works/pi-coding-agent";

// Optional Pi / T3 Code extension: adds a local "Budget Specialist (Local)" provider.
// A message asking for a Purchase Inbox sync runs `scripts/sync_purchase_inbox.py`;
// any other text is sent to the local Ollama model and returned as a JSON draft without logging.
//
// Configure via environment variables (or update the defaults below):
//   BUDGET_WORKFLOW_DIR     - path to this repository (default: current working directory)
//   BUDGET_SPECIALIST_URL   - Ollama base URL (default: http://127.0.0.1:11434)
//   BUDGET_SPECIALIST_MODEL - Ollama model ID (default: budget-specialist-lfm3)
//   BUDGET_TIMEZONE         - IANA timezone (default: America/New_York)

const OLLAMA = process.env.BUDGET_SPECIALIST_URL?.replace(/\/api\/chat$/, "") || "http://127.0.0.1:11434";
const MODEL_ID = process.env.BUDGET_SPECIALIST_MODEL || "budget-specialist-lfm3";
const TIMEZONE = process.env.BUDGET_TIMEZONE || "America/New_York";
const BUDGET_DIR = process.env.BUDGET_WORKFLOW_DIR || process.cwd();
const PYTHON = path.join(BUDGET_DIR, ".venv", "bin", "python3");
const SYNC_SCRIPT = path.join(BUDGET_DIR, "scripts", "sync_purchase_inbox.py");

const SYNC_REQUEST =
  /^\s*(?:please\s+)?(?:(?:dry[- ]run|run)\s+(?:the\s+)?(?:daily\s+)?purchase inbox sync|sync(?:\s+my)?\s+(?:purchases|purchase inbox)|update my budget|log my receipts)\b/i;

function lastUserText(context: TranscriptContext): string {
  const message = [...context.messages].reverse().find((m) => m.role === "user");
  if (!message) return "";
  const text =
    typeof message.content === "string"
      ? message.content
      : message.content.map((part) => (part.type === "text" ? part.text : "")).join("\n");
  // Strip any scheduled-task prefix added by the host harness.
  return text.replace(/^\s*\[T3 Code:[^\n]*\]\s*/, "").trim();
}

function runSync(dryRun: boolean, signal?: AbortSignal): Promise<string> {
  return new Promise((resolve, reject) => {
    const child = spawn(PYTHON, [SYNC_SCRIPT, ...(dryRun ? ["--dry-run"] : [])], { signal });
    let out = "";
    let err = "";
    child.stdout.on("data", (d) => (out += d));
    child.stderr.on("data", (d) => (err += d));
    child.on("error", reject);
    // Exit 2 means the workbook is open in Excel: a normal, reported outcome.
    child.on("close", (code) =>
      code === 0 || code === 2
        ? resolve(out.trim())
        : reject(new Error(out.trim() || err.trim() || `Purchase Inbox sync exited ${code}`)),
    );
  });
}

async function readPurchase(modelId: string, text: string, usage: AssistantMessage["usage"], signal?: AbortSignal) {
  const today = new Intl.DateTimeFormat("en-CA", { timeZone: TIMEZONE }).format(new Date());
  const response = await fetch(`${OLLAMA}/api/chat`, {
    method: "POST",
    headers: { "content-type": "application/json" },
    signal,
    body: JSON.stringify({
      model: modelId,
      stream: false,
      think: false,
      format: "json",
      messages: [{ role: "user", content: `today_date: ${today}\n\n${text}` }],
    }),
  });
  if (!response.ok) throw new Error(`Ollama returned ${response.status}: ${(await response.text()).slice(0, 300)}`);
  const body = (await response.json()) as {
    message: { content: string };
    prompt_eval_count?: number;
    eval_count?: number;
  };
  usage.input = body.prompt_eval_count ?? 0;
  usage.output = body.output_eval_count ?? 0;
  usage.totalTokens = usage.input + usage.output;
  const draft = JSON.stringify(JSON.parse(body.message.content), null, 2);
  return `\`\`\`json\n${draft}\n\`\`\`\nDraft only: nothing was logged. To sync the Purchase Inbox, send "sync my purchases".`;
}

function stream(model: Model<any>, context: TranscriptContext, options?: SimpleStreamOptions): AssistantMessageEventStream {
  const events = createAssistantMessageEventStream();
  const output: AssistantMessage = {
    role: "assistant",
    content: [],
    api: model.api,
    provider: model.provider,
    model: model.id,
    usage: {
      input: 0,
      output: 0,
      cacheRead: 0,
      cacheWrite: 0,
      totalTokens: 0,
      cost: { input: 0, output: 0, cacheRead: 0, cacheWrite: 0, total: 0 },
    },
    stopReason: "pending",
    timestamp: Date.now(),
  };
  (async () => {
    events.push({ type: "start", partial: output });
    try {
      const text = lastUserText(context);
      const reply = SYNC_REQUEST.test(text)
        ? await runSync(/^[^\n]*\bdry[- ]run\b/i.test(text), options?.signal)
        : await readPurchase(model.id, text, output.usage, options?.signal);
      const block = { type: "text" as const, text: "" };
      output.content.push(block);
      events.push({ type: "text_start", contentIndex: 0, partial: output });
      block.text = reply;
      events.push({ type: "text_delta", contentIndex: 0, delta: reply, partial: output });
      events.push({ type: "text_end", contentIndex: 0, content: reply, partial: output });
      output.stopReason = "stop";
      events.push({ type: "done", reason: "stop", message: output });
    } catch (error) {
      output.stopReason = options?.signal?.aborted ? "aborted" : "error";
      output.errorMessage = error instanceof Error ? error.message : String(error);
      events.push({ type: "error", reason: output.stopReason, error: output });
    }
    events.end();
  })();
  return events;
}

export default function budgetSpecialist(pi: ExtensionAPI) {
  pi.registerProvider("budget", {
    name: "Budget (Local)",
    baseUrl: OLLAMA,
    apiKey: "ollama",
    api: "budget-specialist",
    streamSimple: stream,
    models: [
      {
        type: "chat",
        id: MODEL_ID,
        name: "Budget Specialist 1.7B (Local)",
        reasoning: false,
        input: ["text"],
        cost: { input: 0, output: 0, cacheRead: 0, cacheWrite: 0 },
        // Only the latest message reaches the model. Large context avoids compaction.
        contextWindow: 131072,
        maxTokens: 2048,
      },
    ],
  });
}
