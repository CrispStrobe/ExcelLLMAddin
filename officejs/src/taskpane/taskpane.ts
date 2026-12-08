import "./taskpane.css";
import { PROVIDERS, getProvider } from "../core/providers";
import { loadSettings, saveSettings } from "../core/config";
import { runPrompt, listModels, LlmSettings } from "../core/llm";
import { runAgent, createApprovalExecutor, nonConflictingTools, PendingAction, ToolExecutor } from "../core/agent";
import { EXCEL_TOOLS, executeExcelTool, WRITE_TOOLS } from "../excelTools";
import { connectMcp, browserMcpFetch } from "../mcp";
import { resilientFetch as fetchLike } from "../browserFetch";
import { usageTracker } from "../core/usage";
import { estimateCost, formatUsd } from "../core/pricing";

/* global setInterval */

// Ready-to-run prompts for the agent box (a lightweight prompt library).
const AGENT_PRESETS: Array<{ label: string; text: string }> = [
  { label: "Sum & highlight", text: "In the first empty cell below column B, put the sum of column B, then bold any cell over 100." },
  { label: "Classify selection", text: "Add a column that classifies each row of my selection as High, Medium, or Low." },
  { label: "Clean data", text: "Trim whitespace and fix capitalization in my selected range, writing the cleaned values back." },
  { label: "Summarize sheet", text: "Read the used range and write a 3-bullet summary of what this sheet contains into a new cell." },
  { label: "Chart it", text: "Create a clustered column chart from my selected range with a sensible title." },
];

/* global Office, document, window */

let allModels: string[] = [];

// Make the pane usable immediately — the script is deferred, so the DOM is ready
// here. We do NOT wait for Office.onReady to populate the dropdown or wire the
// buttons (that wait is what left the pane empty/unusable while the host warmed
// up). Only reading saved settings needs the Office host.
function initUi(): void {
  populateProviders();
  byId<HTMLButtonElement>("save").onclick = onSave;
  byId<HTMLButtonElement>("test").onclick = onTest;
  byId<HTMLButtonElement>("refreshModels").onclick = onRefreshModels;
  byId<HTMLSelectElement>("provider").onchange = onProviderChange;
  byId<HTMLInputElement>("modelFilter").oninput = () =>
    renderModels(byId<HTMLInputElement>("modelFilter").value);
  byId<HTMLSelectElement>("modelSelect").onchange = onPickModel;
  byId<HTMLButtonElement>("reload").onclick = () => window.location.reload();
  byId<HTMLButtonElement>("agentRun").onclick = onAgentRun;
  byId<HTMLButtonElement>("agentApply").onclick = onAgentApply;
  buildPresets();
  byId<HTMLAnchorElement>("usageReset").onclick = (e) => {
    e.preventDefault();
    usageTracker.reset();
    renderUsage();
  };
  renderUsage();
  // Custom-function calls report into the same tracker; poll so the meter reflects them.
  setInterval(renderUsage, 3000);
  updateKeyHint();
}

/** Deps for pane-initiated calls, feeding the shared usage meter. */
function paneDeps() {
  return { fetch: fetchLike, onUsage: usageTracker.add.bind(usageTracker) };
}

function buildPresets(): void {
  const box = byId<HTMLDivElement>("agentPresets");
  box.textContent = "";
  for (const p of AGENT_PRESETS) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "chip";
    b.textContent = p.label;
    b.title = p.text;
    b.onclick = () => {
      byId<HTMLTextAreaElement>("agentInput").value = p.text;
    };
    box.appendChild(b);
  }
}

function renderUsage(): void {
  const t = usageTracker.total();
  const el = byId<HTMLParagraphElement>("usage");
  if (t.calls === 0) {
    el.innerHTML = 'No usage yet. <a id="usageReset" href="#" class="link">reset</a>';
  } else {
    // Cost is an estimate at the currently-selected model's list price.
    const model = byId<HTMLInputElement>("model").value.trim();
    const cost = estimateCost(t, model);
    const costStr = cost != null ? ` ≈ ${formatUsd(cost)}` : "";
    el.innerHTML =
      `${t.totalTokens.toLocaleString()} tokens this session${costStr} ` +
      `<span class="muted">(${t.promptTokens.toLocaleString()} in / ${t.completionTokens.toLocaleString()} out, ${t.calls} calls)</span> ` +
      `<a id="usageReset" href="#" class="link">reset</a>`;
  }
  // Re-bind the reset link (innerHTML replaced it).
  const reset = document.getElementById("usageReset") as HTMLAnchorElement | null;
  if (reset) {
    reset.onclick = (e) => {
      e.preventDefault();
      usageTracker.reset();
      renderUsage();
    };
  }
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", initUi);
} else {
  initUi();
}

// Fill in the user's saved settings once the Office host (storage) is ready.
Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    loadSettings()
      .then(setForm)
      .catch(() => {
        /* keep defaults on failure */
      });
  }
});

let pending: PendingAction[] = [];

async function onAgentRun(): Promise<void> {
  const input = byId<HTMLTextAreaElement>("agentInput").value.trim();
  const log = byId<HTMLDivElement>("agentLog");
  const applyBtn = byId<HTMLButtonElement>("agentApply");
  if (!input) {
    log.textContent = "Type an instruction first.";
    return;
  }
  const settings = readForm();
  const auto = byId<HTMLInputElement>("agentAuto").checked;
  pending = [];
  applyBtn.style.display = "none";
  log.textContent = "Working…";
  try {
    let tools = EXCEL_TOOLS;
    let base: ToolExecutor = executeExcelTool;

    if (settings.mcpUrl) {
      log.textContent = "Connecting to MCP server…";
      const conn = await connectMcp({ url: settings.mcpUrl }, browserMcpFetch);
      const external = nonConflictingTools(EXCEL_TOOLS, conn.tools);
      const mcpNames = new Set(external.map((t) => t.name));
      tools = [...EXCEL_TOOLS, ...external];
      base = async (name, args) => (mcpNames.has(name) ? conn.executor(name, args) : executeExcelTool(name, args));
      log.textContent = `MCP: added ${external.length} tool(s). Working…`;
    }

    let executor: ToolExecutor = base;
    let queued: PendingAction[] = [];
    if (!auto) {
      const wrapped = createApprovalExecutor(base, (n) => WRITE_TOOLS.has(n));
      executor = wrapped.executor;
      queued = wrapped.pending;
    }
    const res = await runAgent(input, tools, settings, paneDeps(), executor);
    renderUsage();
    const lines = res.steps.map((s) => `• ${s.tool}(${clip(JSON.stringify(s.args))}) → ${clip(s.result)}`);
    lines.push("", res.finalText || "(done)");
    log.textContent = lines.join("\n");
    if (!auto && queued.length) {
      pending = queued;
      applyBtn.textContent = `Apply ${pending.length} change${pending.length > 1 ? "s" : ""}`;
      applyBtn.style.display = "";
    }
  } catch (e) {
    log.textContent = errText(e);
  }
}

async function onAgentApply(): Promise<void> {
  const log = byId<HTMLDivElement>("agentLog");
  const applyBtn = byId<HTMLButtonElement>("agentApply");
  applyBtn.disabled = true;
  log.textContent += "\n\nApplying…";
  for (const a of pending) {
    let r: string;
    try {
      r = await executeExcelTool(a.name, a.args);
    } catch (e) {
      r = errText(e);
    }
    log.textContent += `\n• ${a.name} → ${clip(r)}`;
  }
  pending = [];
  applyBtn.style.display = "none";
  applyBtn.disabled = false;
}

function clip(s: string): string {
  return s.length > 90 ? s.slice(0, 90) + "…" : s;
}

function populateProviders(): void {
  const sel = byId<HTMLSelectElement>("provider");
  sel.innerHTML = "";
  for (const spec of Object.values(PROVIDERS)) {
    const opt = document.createElement("option");
    opt.value = spec.id;
    opt.textContent = spec.label;
    sel.appendChild(opt);
  }
}

function setForm(s: LlmSettings): void {
  byId<HTMLSelectElement>("provider").value = s.provider;
  byId<HTMLInputElement>("model").value = s.model || "";
  byId<HTMLInputElement>("apiKey").value = s.apiKey || "";
  byId<HTMLInputElement>("baseUrl").value = s.baseUrl || "";
  byId<HTMLInputElement>("proxyUrl").value = s.proxyUrl || "";
  byId<HTMLInputElement>("embedModel").value = s.embedModel || "";
  byId<HTMLInputElement>("mcpUrl").value = s.mcpUrl || "";
  byId<HTMLInputElement>("imageApiKey").value = s.imageApiKey || "";
  byId<HTMLTextAreaElement>("systemPrompt").value = s.systemPrompt || "";
}

function readForm(): LlmSettings {
  return {
    provider: byId<HTMLSelectElement>("provider").value,
    model: byId<HTMLInputElement>("model").value.trim(),
    apiKey: byId<HTMLInputElement>("apiKey").value.trim(),
    baseUrl: byId<HTMLInputElement>("baseUrl").value.trim(),
    proxyUrl: byId<HTMLInputElement>("proxyUrl").value.trim(),
    embedModel: byId<HTMLInputElement>("embedModel").value.trim(),
    mcpUrl: byId<HTMLInputElement>("mcpUrl").value.trim(),
    imageApiKey: byId<HTMLInputElement>("imageApiKey").value.trim(),
    systemPrompt: byId<HTMLTextAreaElement>("systemPrompt").value.trim(),
  };
}

async function onSave(): Promise<void> {
  try {
    await saveSettings(readForm());
    setStatus("Saved.", "ok");
  } catch (e) {
    setStatus(errText(e), "err");
  }
}

async function onTest(): Promise<void> {
  setStatus("Testing…", "");
  try {
    const reply = await runPrompt("Reply with exactly: Hello from Excel", readForm(), paneDeps());
    renderUsage();
    setStatus("OK: " + reply, "ok");
  } catch (e) {
    setStatus(errText(e), "err");
  }
}

async function onRefreshModels(): Promise<void> {
  setStatus("Loading models…", "");
  try {
    allModels = await listModels(readForm(), { fetch: fetchLike });
    byId<HTMLInputElement>("modelFilter").classList.remove("hidden");
    byId<HTMLSelectElement>("modelSelect").classList.remove("hidden");
    renderModels(byId<HTMLInputElement>("modelFilter").value);
    setStatus(`${allModels.length} models — filter, then click one to select.`, "ok");
  } catch (e) {
    setStatus(errText(e), "err");
  }
}

function renderModels(filter: string): void {
  const sel = byId<HTMLSelectElement>("modelSelect");
  const f = filter.trim().toLowerCase();
  const matches = f ? allModels.filter((m) => m.toLowerCase().includes(f)) : allModels;
  sel.innerHTML = "";
  for (const m of matches.slice(0, 500)) {
    const opt = document.createElement("option");
    opt.value = m;
    opt.textContent = m;
    sel.appendChild(opt);
  }
  sel.size = Math.min(8, Math.max(2, matches.length));
}

function onPickModel(): void {
  const sel = byId<HTMLSelectElement>("modelSelect");
  if (sel.value) byId<HTMLInputElement>("model").value = sel.value;
}

function onProviderChange(): void {
  // Different provider -> different model catalog; hide the stale picker.
  allModels = [];
  byId<HTMLInputElement>("modelFilter").classList.add("hidden");
  byId<HTMLSelectElement>("modelSelect").classList.add("hidden");
  updateKeyHint();
}

function updateKeyHint(): void {
  const spec = getProvider(byId<HTMLSelectElement>("provider").value);
  const key = byId<HTMLInputElement>("apiKey");
  key.disabled = !!spec && !spec.requiresKey;
  key.placeholder = spec && !spec.requiresKey ? "(no key needed)" : "sk-…";
}

function errText(e: unknown): string {
  return e instanceof Error ? e.message : String(e);
}

function setStatus(msg: string, kind: "ok" | "err" | ""): void {
  const el = byId<HTMLParagraphElement>("status");
  el.textContent = msg;
  el.className = "status " + kind;
}

function byId<T extends HTMLElement>(id: string): T {
  const el = document.getElementById(id);
  if (!el) throw new Error(`Missing element #${id}`);
  return el as T;
}
