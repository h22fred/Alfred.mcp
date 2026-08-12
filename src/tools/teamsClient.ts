import type { ProgressFn } from "../auth/tokenExtractor.js";

// ---------------------------------------------------------------------------
// Teams webhook config — loaded from ~/.alfred-config.json on startup,
// can be overridden at runtime via configure_teams_webhook tool
// ---------------------------------------------------------------------------

let webhookUrl: string | null = null;

function isValidWebhookUrl(url: string): boolean {
  try {
    const parsed = new URL(url);
    return parsed.protocol === "https:" &&
      parsed.hostname.endsWith(".webhook.office.com");
  } catch { return false; }
}

// Auto-load webhook from persistent config
try {
  const fs = await import("fs");
  const os = await import("os");
  const cfgPath = `${os.default.homedir()}/.alfred-config.json`;
  if (fs.default.existsSync(cfgPath)) {
    const cfg = JSON.parse(fs.default.readFileSync(cfgPath, "utf-8"));
    if (cfg.teamsWebhook) {
      if (!isValidWebhookUrl(cfg.teamsWebhook)) {
        console.error("[teams] Webhook URL in config rejected — not a valid Microsoft/Office webhook URL");
      } else {
        webhookUrl = cfg.teamsWebhook;
        console.error("[teams] Webhook URL loaded from config");
      }
    }
  }
} catch (e) { process.stderr.write(`[alfred:warn] failed to load webhook config: ${e instanceof Error ? e.message : String(e)}\n`); }

export function setTeamsWebhook(url: string): void {
  if (!isValidWebhookUrl(url)) {
    throw new Error("Invalid webhook URL. Must be an HTTPS URL on *.webhook.office.com");
  }
  webhookUrl = url;
  console.error("[teams] Webhook URL configured");
}

// ---------------------------------------------------------------------------
// Post notification to Teams channel via incoming webhook
// ---------------------------------------------------------------------------

export async function postAdaptiveCard(
  card: Record<string, unknown>,
  progress: ProgressFn = () => {}
): Promise<void> {
  if (!webhookUrl) throw new Error("Teams webhook not configured. Use configure_teams_webhook first.");
  progress("📣 Posting to Teams...");
  const payload = JSON.stringify({
    type: "message",
    attachments: [{
      contentType: "application/vnd.microsoft.card.adaptive",
      content: card,
    }],
  });
  const sizeKb = payload.length / 1024;
  progress(`📦 Card payload: ${sizeKb.toFixed(1)}KB`);
  if (sizeKb > 27) {
    progress(`⚠️  Card payload is ${sizeKb.toFixed(1)}KB — Teams limit is ~28KB, card may be silently dropped`);
  }
  const res = await fetch(webhookUrl, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: payload,
    signal: AbortSignal.timeout(15_000),
  });
  const responseText = await res.text().catch(() => "");
  if (!res.ok) {
    throw new Error(`Teams webhook error: ${res.status} ${res.statusText}${responseText ? ` — ${responseText}` : ""}`);
  }
  // Teams returns "1" on success, anything else is a silent error
  if (responseText && responseText !== "1") {
    progress(`⚠️  Teams response: ${responseText}`);
    if (responseText.toLowerCase().includes("failed") || responseText.toLowerCase().includes("error")) {
      throw new Error(`Teams rejected the card: ${responseText}`);
    }
  }
  progress("✅ Posted to Teams");
}

export async function postTeamsNotification(
  title: string,
  body: string,
  progress: ProgressFn = () => {}
): Promise<void> {
  if (!webhookUrl) {
    throw new Error(
      "Teams webhook not configured.\n" +
      "Use the configure_teams_webhook tool to set your Teams incoming webhook URL."
    );
  }

  progress(`📣 Posting Teams notification: "${title}"...`);

  // Adaptive Card payload
  const card = {
    type: "message",
    attachments: [{
      contentType: "application/vnd.microsoft.card.adaptive",
      content: {
        $schema: "http://adaptivecards.io/schemas/adaptive-card.json",
        type: "AdaptiveCard",
        version: "1.4",
        body: [
          { type: "TextBlock", text: title, weight: "Bolder", size: "Large", wrap: true },
          { type: "TextBlock", text: body, wrap: true, spacing: "Medium" },
        ],
      },
    }],
  };

  const res = await fetch(webhookUrl, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(card),
    signal: AbortSignal.timeout(15_000),
  });

  if (!res.ok) {
    const text = await res.text().catch(() => "");
    throw new Error(`Teams webhook error: ${res.status} ${res.statusText}${text ? ` — ${text}` : ""}`);
  }

  progress("✅ Teams notification sent");
}
