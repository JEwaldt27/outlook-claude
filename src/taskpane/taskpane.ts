import {
  describeError,
  loadSettings,
  saveSettings,
  streamClaude,
  type Settings,
  type StreamHandle,
} from "./claude";

type Mode = "read" | "compose";

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

let settings: Settings = loadSettings();
let mode: Mode = "read";
let current: StreamHandle | null = null;
let lastAction = "";

Office.onReady((info) => {
  if (info.host !== Office.HostType.Outlook) {
    setStatus("This add-in runs inside Outlook.", true);
    return;
  }
  wireUi();
  refreshForItem();
  // Pinned task pane: update when the user selects another message.
  Office.context.mailbox.addHandlerAsync?.(Office.EventType.ItemChanged, () => refreshForItem());
});

function wireUi(): void {
  $<HTMLInputElement>("api-key").value = settings.apiKey;
  $<HTMLSelectElement>("model").value = settings.model;
  $<HTMLInputElement>("tone").value = settings.tone;
  if (!settings.apiKey) $("settings").hidden = false;

  $("settings-toggle").onclick = () => ($("settings").hidden = !$("settings").hidden);
  $("save-settings").onclick = () => {
    settings = {
      apiKey: $<HTMLInputElement>("api-key").value.trim(),
      model: $<HTMLSelectElement>("model").value,
      tone: $<HTMLInputElement>("tone").value.trim(),
    };
    saveSettings(settings);
    $("settings").hidden = true;
    setStatus("Settings saved.");
  };

  document.querySelectorAll<HTMLButtonElement>("[data-action]").forEach((btn) => {
    btn.onclick = () => run(btn.dataset.action!);
  });
  $("ask").onclick = () => {
    const q = $<HTMLTextAreaElement>("prompt").value.trim();
    if (q) run("ask", q);
  };
  $<HTMLTextAreaElement>("prompt").onkeydown = (e) => {
    if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) $("ask").click();
  };

  $("copy").onclick = async () => {
    await navigator.clipboard.writeText(outputText());
    setStatus("Copied.");
  };
  $("insert").onclick = () => {
    const item = Office.context.mailbox.item as Office.MessageRead;
    item.displayReplyForm({ htmlBody: toHtml(outputText()) });
  };
  $("replace").onclick = () => replaceDraftBody(outputText());
  $("stop").onclick = () => current?.abort();
}

function refreshForItem(): void {
  const item = Office.context.mailbox.item;
  if (!item) {
    $("mode-label").textContent = "Select a message.";
    $("read-actions").hidden = $("compose-actions").hidden = true;
    return;
  }
  // In compose mode, subject is an object with getAsync; in read mode it is a string.
  mode = typeof (item as Office.MessageRead).subject === "string" ? "read" : "compose";
  $("read-actions").hidden = mode !== "read";
  $("compose-actions").hidden = mode !== "compose";
  $("mode-label").textContent =
    mode === "read" ? "Reading a message" : "Composing a message";
  $("output-wrap").hidden = true;
  setStatus("");
}

// ---------- Email access ----------

function getBodyText(): Promise<string> {
  return new Promise((resolve, reject) => {
    Office.context.mailbox.item!.body.getAsync(Office.CoercionType.Text, (r) =>
      r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(r.error),
    );
  });
}

function getComposeSubject(): Promise<string> {
  return new Promise((resolve) => {
    (Office.context.mailbox.item as Office.MessageCompose).subject.getAsync((r) =>
      resolve(r.status === Office.AsyncResultStatus.Succeeded ? r.value : ""),
    );
  });
}

async function describeEmail(): Promise<string> {
  const body = await getBodyText();
  if (mode === "read") {
    const item = Office.context.mailbox.item as Office.MessageRead;
    const from = item.from ? `${item.from.displayName} <${item.from.emailAddress}>` : "unknown";
    const to = (item.to ?? []).map((r) => r.displayName || r.emailAddress).join(", ");
    return `<email>\nFrom: ${from}\nTo: ${to}\nDate: ${item.dateTimeCreated?.toString() ?? ""}\nSubject: ${item.subject}\n\n${body}\n</email>`;
  }
  const subject = await getComposeSubject();
  return `<email>\nSubject: ${subject}\n\n${body}\n</email>`;
}

function replaceDraftBody(text: string): void {
  const item = Office.context.mailbox.item as Office.MessageCompose;
  item.body.setAsync(toHtml(text), { coercionType: Office.CoercionType.Html }, (r) =>
    setStatus(
      r.status === Office.AsyncResultStatus.Succeeded ? "Draft replaced." : `Could not replace draft: ${r.error.message}`,
      r.status !== Office.AsyncResultStatus.Succeeded,
    ),
  );
}

// ---------- Prompts ----------

function buildInstruction(action: string, question?: string): string {
  const me = Office.context.mailbox.userProfile.displayName;
  const tone = settings.tone ? ` Use this tone: ${settings.tone}.` : "";
  switch (action) {
    case "summarize":
      return "Summarize this email in 2-4 short bullet points. Lead with what, if anything, the reader needs to do.";
    case "actions":
      return "List the action items, requests, questions and deadlines in this email as bullets, noting who owns each. If there are none, say so in one line.";
    case "reply":
      return `Draft a reply to this email from ${me}. Address every question or request in it. Leave [brackets] where information only ${me} would know is needed.${tone}`;
    case "improve":
      return `This is a draft ${me} is writing. Rewrite it to be clearer and better organized while keeping its meaning, facts and intent.${tone}`;
    case "shorten":
      return `This is a draft ${me} is writing. Rewrite it to be noticeably shorter while keeping every essential point.${tone}`;
    case "formal":
      return `This is a draft ${me} is writing. Rewrite it in a more formal, professional register while keeping its meaning.`;
    default:
      return `${me} asks about this email: ${question}`;
  }
}

// ---------- Run ----------

async function run(action: string, question?: string): Promise<void> {
  if (!settings.apiKey) {
    $("settings").hidden = false;
    setStatus("Add your Anthropic API key first.", true);
    return;
  }
  current?.abort();
  lastAction = action;
  setBusy(true);
  setStatus("Reading email...");
  $("output-wrap").hidden = false;
  $("output").textContent = "";
  updateOutputButtons(false);

  try {
    const email = await describeEmail();
    setStatus("Asking Claude...");
    current = streamClaude(
      settings,
      `${email}\n\n${buildInstruction(action, question)}`,
      (text) => ($("output").textContent = text),
    );
    $("output").textContent = await current.done;
    setStatus("");
    updateOutputButtons(true);
  } catch (err) {
    setStatus(describeError(err), true);
    updateOutputButtons(outputText().length > 0);
  } finally {
    current = null;
    setBusy(false);
  }
}

function updateOutputButtons(finished: boolean): void {
  const draftish = ["reply", "improve", "shorten", "formal"].includes(lastAction);
  $("copy").hidden = !finished;
  $("insert").hidden = !(finished && mode === "read" && lastAction === "reply");
  $("replace").hidden = !(finished && mode === "compose" && draftish);
  $("stop").hidden = finished;
}

function setBusy(busy: boolean): void {
  document.querySelectorAll<HTMLButtonElement>("[data-action], #ask").forEach((b) => (b.disabled = busy));
}

function setStatus(msg: string, isError = false): void {
  const el = $("status");
  el.textContent = msg;
  el.classList.toggle("error", isError);
}

function outputText(): string {
  return $("output").textContent ?? "";
}

function toHtml(text: string): string {
  const escaped = text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  return escaped
    .split(/\n{2,}/)
    .map((p) => `<p>${p.replace(/\n/g, "<br>")}</p>`)
    .join("");
}
