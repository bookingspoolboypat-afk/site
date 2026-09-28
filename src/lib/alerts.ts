import "server-only";
import { site } from "./site";
import { logEvent, one } from "./db";
import { sendMail, layout, h, p, esc } from "./email";

/**
 * Record a failure and email the owner. At most one alert email per source per hour,
 * so a broken cron can't flood the inbox. Never throws.
 */
export async function alert(source: string, err: unknown, context?: Record<string, unknown>) {
  const message = err instanceof Error ? err.message : String(err);
  const stack = err instanceof Error ? err.stack : undefined;
  console.error(`[alert:${source}]`, message, context ?? "");
  await logEvent("error", source, message, { ...context, stack });
  if (!site.ownerEmail) return;
  try {
    const recent = await one(
      "SELECT 1 AS x FROM email_log WHERE kind = 'alert' AND ref = $1 AND created_at > NOW() - INTERVAL '1 hour' LIMIT 1",
      [source],
    );
    if (recent) return;
    await sendMail({
      to: site.ownerEmail,
      kind: "alert",
      ref: source,
      subject: `[${site.name}] ${source} failed: ${message.slice(0, 80)}`,
      html: layout(
        h(`${source} failed`) +
          p(`<b>${esc(message)}</b>`) +
          (context ? p(`<pre style="font-size:12px;white-space:pre-wrap;background:#f3f4f6;padding:10px;border-radius:6px;">${esc(JSON.stringify(context, null, 2).slice(0, 3000))}</pre>`) : "") +
          (stack ? p(`<pre style="font-size:11px;white-space:pre-wrap;color:#6b7280;">${esc(stack.slice(0, 2000))}</pre>`) : "") +
          p(`Logged at ${new Date().toISOString()}. Further alerts from this source are muted for an hour. See the README "When something breaks" section.`),
      ),
    });
  } catch (e) {
    console.error("alert email failed", e);
  }
}
