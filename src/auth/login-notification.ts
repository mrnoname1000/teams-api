import { createServer } from "node:http";
import type { BrowserContext, Page } from "playwright";

interface LocalPageServer {
  origin: string;
  close(): Promise<void>;
}

async function startLocalPage(): Promise<LocalPageServer> {
  const server = createServer((_request, response) => {
    response.writeHead(200, {
      "Content-Type": "text/html; charset=utf-8",
      "Cache-Control": "no-store",
    });
    response.end("<!doctype html><title>Teams login notification</title>");
  });
  await new Promise<void>((resolve, reject) => {
    server.once("error", reject);
    server.listen(0, "127.0.0.1", () => {
      server.removeListener("error", reject);
      resolve();
    });
  });
  const address = server.address();
  if (!address || typeof address === "string")
    throw new Error("Could not start notification server");
  return {
    origin: `http://127.0.0.1:${address.port}`,
    close: () =>
      new Promise<void>((resolve, reject) =>
        server.close((error) => (error ? reject(error) : resolve())),
      ),
  };
}

/** Emit once when the same specific prompt persists for the configured interval. */
export function createPromptDebouncer(
  delayMs: number,
): (prompt: string | null, now: number) => boolean {
  let last: string | null = null;
  let since = 0;
  let notified = false;
  return (prompt, now) => {
    if (prompt !== last) {
      last = prompt;
      since = now;
      notified = false;
    }
    if (!prompt || notified || now - since < delayMs) return false;
    notified = true;
    return true;
  };
}

/** Create a temporary notification page without selecting its tab. */
export async function createLoginNotification(
  context: BrowserContext,
  login: Page,
  start: () => Promise<LocalPageServer> = startLocalPage,
): Promise<{ close(): Promise<void> }> {
  const server = await start();
  let dummy: Page | undefined;
  let closing: Promise<void> | undefined;
  const close = () => {
    closing ??= (async () => {
      try {
        if (dummy && !dummy.isClosed()) await dummy.close();
      } finally {
        await server.close();
      }
    })();
    return closing;
  };
  try {
    const browser = context.browser();
    if (!browser) throw new Error("Browser is not available for notifications");
    const session = await browser.newBrowserCDPSession();
    try {
      const [page] = await Promise.all([
        context.waitForEvent("page", { timeout: 10000 }),
        session.send("Target.createTarget", {
          url: "about:blank",
          background: true,
        }),
      ]);
      dummy = page;
    } finally {
      await session.detach();
    }
    await context.grantPermissions(["notifications"], {
      origin: server.origin,
    });
    await dummy.exposeFunction("teamsLoginNotificationClicked", async () => {
      await close();
      if (!login.isClosed()) await login.bringToFront();
    });
    await dummy.goto(server.origin, { waitUntil: "domcontentloaded" });
    await dummy.evaluate(`(() => {
      if (Notification.permission !== 'granted') throw new Error('Notification permission denied');
      const notification = new Notification('Microsoft Teams sign-in', { body: 'Sign-in needs your attention. Click to open the login window.' });
      notification.onclick = () => { window.teamsLoginNotificationClicked(); };
    })()`);
    return { close };
  } catch (error) {
    await close();
    throw error;
  }
}

/** Identify visible sign-in controls without reading or recording their values. */
export async function detectLoginPrompt(page: Page): Promise<string | null> {
  let host: string;
  try {
    host = new URL(page.url()).hostname.toLowerCase();
  } catch {
    return null;
  }
  if (host !== "login.microsoftonline.com" && host !== "login.microsoft.com")
    return null;
  return page
    .evaluate(
      `(() => {
    const visible = (element) => !!(element && element.getClientRects().length && getComputedStyle(element).visibility !== 'hidden' && !element.disabled);
    if ([...document.querySelectorAll('input[type="password"]')].some(visible)) return 'password';
    if ([...document.querySelectorAll('input[name="loginfmt"], input[type="email"]')].some(visible)) return 'email';
    if ([...document.querySelectorAll('input[name="otc"], input[autocomplete="one-time-code"]')].some(visible)) return 'verification-code';
    if ([...document.querySelectorAll('[data-test-id="accountListItem"]')].some(visible)) return 'account-selection';
    if ([...document.querySelectorAll('h1, h2, [role="heading"]')].some(element => visible(element) && /approve sign.in request|check your authenticator app|verify your identity/i.test(element.textContent || ''))) return 'approval';
    return null;
  })()`,
    )
    .catch(() => null) as Promise<string | null>;
}
