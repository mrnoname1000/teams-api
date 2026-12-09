/**
 * Interactive browser login for Teams.
 *
 * Opens a Chromium window (Playwright's bundled browser or an installed
 * Chrome/Edge), navigates to Teams, and waits for the user to complete
 * login manually. Works on all platforms (macOS, Windows, Linux).
 *
 * When `headless: true` is specified, the browser starts off-screen.
 * If a cached session resolves automatically, the user never sees a
 * window. Otherwise, after `headlessTimeoutMs` (default 30 s), the
 * headless browser is closed and a visible one is launched so the user
 * can complete MFA / passkey prompts.
 */

import { existsSync } from "node:fs";
import type { TeamsToken, InteractiveLoginOptions } from "../types.js";
import { launchBackgroundBrowser } from "../background-browser.js";
import { resolveTeamsRegion } from "../region.js";
import { diagnosePageState } from "./page-diagnostics.js";
import {
  createLoginNotification,
  createPromptDebouncer,
  detectLoginPrompt,
} from "./login-notification.js";
import type { BrowserContext, Page } from "playwright";
import {
  launchInteractiveBrowserContext,
  getDefaultBrowserProfileDir,
} from "../browser-runtime.js";
import {
  captureTokensFromPage,
  TOKEN_INTERCEPT_TIMEOUT,
  PAGE_STATE_POLL_INTERVAL,
  type LogFunction,
} from "./token-capture.js";

const TEAMS_URL = "https://teams.cloud.microsoft/";
const INTERACTIVE_LOGIN_TIMEOUT = 5 * 60 * 1_000;
const DEFAULT_HEADLESS_TIMEOUT_MS = 30_000;

/**
 * Navigate to Teams, optionally pre-fill email, and wait for login.
 * Returns the captured token bundle once Teams loads.
 */
async function navigateAndCapture(
  context: BrowserContext,
  options: InteractiveLoginOptions | undefined,
  log: LogFunction,
  notify = false,
): Promise<TeamsToken> {
  const debounce = createPromptDebouncer(6000);
  let notification:
    | Awaited<ReturnType<typeof createLoginNotification>>
    | undefined;
  const checkPrompt = async (page: Page) => {
    if (!notify || !debounce(await detectLoginPrompt(page), Date.now())) return;
    try {
      await notification?.close();
      notification = await createLoginNotification(context, page);
      log(
        "Sign-in needs your attention; click the Chrome notification to open it.",
      );
    } catch (error) {
      log(
        `Could not display sign-in notification: ${(error as Error).message}`,
      );
    }
  };
  try {
    return await navigateAndCapturePage(context, options, log, checkPrompt);
  } finally {
    await notification
      ?.close()
      .catch((error) => log(`Could not close notification: ${error.message}`));
  }
}

async function navigateAndCapturePage(
  context: BrowserContext,
  options: InteractiveLoginOptions | undefined,
  log: LogFunction,
  checkPrompt: (page: Page) => Promise<void>,
): Promise<TeamsToken> {
  const existingPages = context.pages();
  const page = existingPages[0] ?? (await context.newPage());
  for (const stalePage of existingPages.slice(1)) {
    await stalePage.close();
  }

  log("Navigating to Teams...");
  await page.goto(TEAMS_URL, {
    waitUntil: "domcontentloaded",
    timeout: INTERACTIVE_LOGIN_TIMEOUT,
  });

  // Pre-fill email if provided
  if (options?.email) {
    try {
      await page.waitForURL(
        /login\.microsoftonline\.com|login\.microsoft\.com/,
        { timeout: 30_000 },
      );

      const emailInput = await page
        .waitForSelector(
          '#i0116, input[name="loginfmt"], input[type="email"]',
          { timeout: 10_000 },
        )
        .catch(() => null);

      if (emailInput) {
        await emailInput.fill(options.email);
        log(`Pre-filled email: ${options.email}`);
      }
    } catch {
      log("Could not pre-fill email (login page may have changed)");
    }
  }

  // Wait for user to complete login, polling page state for diagnostics
  log("Waiting for you to complete login in the browser window...");
  const loginDeadline = Date.now() + INTERACTIVE_LOGIN_TIMEOUT;
  while (Date.now() < loginDeadline) {
    const state = await diagnosePageState(page);
    if (state.phase === "teams-loaded" || state.phase === "teams-loading") {
      log(`Reached Teams: ${state.detail}`);
      break;
    }
    log(`Login progress: ${state.detail}`);
    await checkPrompt(page);
    await new Promise((resolve) =>
      setTimeout(resolve, PAGE_STATE_POLL_INTERVAL),
    );
  }

  if (
    !page.url().includes("teams.cloud.microsoft") &&
    !page.url().includes("teams.microsoft.com")
  ) {
    const state = await diagnosePageState(page);
    throw new Error(
      `Login did not complete within ${INTERACTIVE_LOGIN_TIMEOUT / 1_000}s. ` +
        `Current state: ${state.phase} — ${state.detail} (URL: ${state.url})`,
    );
  }

  log("Login detected, capturing token...");

  const {
    skypeToken,
    region,
    bearerToken,
    substrateToken,
    amsToken,
    sharePointToken,
    sharePointHost,
  } = await captureTokensFromPage(page, log, TOKEN_INTERCEPT_TIMEOUT);

  return {
    skypeToken,
    region: resolveTeamsRegion(options?.region, region),
    bearerToken,
    substrateToken,
    amsToken,
    sharePointToken,
    sharePointHost,
  };
}

/**
 * Acquire a Teams skype token via interactive browser login.
 *
 * Opens a Chromium window, navigates to Teams, and waits for the user
 * to complete login manually. Once Teams loads, the skype token is
 * captured via CDP Fetch interception.
 *
 * When `headless: true` is passed, the browser starts off-screen.
 * If the login completes automatically (e.g. from a cached session in
 * the persistent browser profile), no window ever appears. If it
 * doesn't complete within `headlessTimeoutMs`, the headless browser is
 * closed and a visible instance is launched for manual interaction.
 */
export async function acquireTokenViaInteractiveLogin(
  options?: InteractiveLoginOptions,
): Promise<TeamsToken> {
  const { chromium } = await import("playwright");
  const log: LogFunction =
    options?.log ?? (options?.verbose ? console.error.bind(console) : () => {});

  const headless = options?.headless ?? false;
  const profileDir = getDefaultBrowserProfileDir();

  if (headless) {
    const timeoutMs = options?.headlessTimeoutMs ?? DEFAULT_HEADLESS_TIMEOUT_MS;
    log(
      `Launching browser in headless mode (timeout: ${timeoutMs / 1_000}s)...`,
    );
    log(`Using browser profile: ${profileDir}`);

    const context = await launchInteractiveBrowserContext(
      chromium,
      log,
      profileDir,
      { headless: true },
    );

    try {
      // Race the login against the headless timeout
      const result = await Promise.race([
        navigateAndCapture(context, options, log),
        new Promise<"timeout">((resolve) =>
          setTimeout(() => resolve("timeout"), timeoutMs),
        ),
      ]);

      if (result !== "timeout") {
        log("Login completed in headless mode — no browser window needed.");
        return result;
      }

      log(
        `Headless login did not complete within ${timeoutMs / 1_000}s. ` +
          "Relaunching browser visibly for manual login...",
      );
    } finally {
      // Always close the headless context before potentially opening a visible one.
      // If we returned a token above, this runs after the return (via finally).
      // If we're falling through to the visible relaunch, we need to close first
      // to release the profile lock.
      await context.close();
    }
  }

  // Visible (non-headless) path — either directly requested or headless timed out
  log("Launching browser for interactive login...");
  log(`Using browser profile: ${profileDir}`);
  if (process.platform === "darwin") {
    const systemChrome =
      "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome";
    const executable = existsSync(systemChrome)
      ? systemChrome
      : chromium.executablePath();
    const background = await launchBackgroundBrowser(
      chromium,
      profileDir,
      executable,
    );
    try {
      return await navigateAndCapture(background.context, options, log, true);
    } finally {
      await background.close();
    }
  }

  const context = await launchInteractiveBrowserContext(
    chromium,
    log,
    profileDir,
    { headless: false },
  );

  try {
    return await navigateAndCapture(context, options, log);
  } finally {
    await context.close();
  }
}
