import { spawn } from "node:child_process";
import { mkdir } from "node:fs/promises";
import type { Browser, BrowserContext, BrowserType } from "playwright";

interface ChromeProcess {
  endpoint: string;
  stop(): Promise<void>;
}

type StartChrome = (
  executable: string,
  profile: string,
) => Promise<ChromeProcess>;

/** Start a dedicated Chrome process without opening its default window. */
export const startBackgroundChrome: StartChrome = async (
  executable,
  profile,
) => {
  await mkdir(profile, { recursive: true, mode: 0o700 });
  const child = spawn(
    executable,
    [
      `--user-data-dir=${profile}`,
      "--remote-debugging-address=127.0.0.1",
      "--remote-debugging-port=0",
      "--no-startup-window",
      "--no-first-run",
      "--no-default-browser-check",
    ],
    { stdio: ["ignore", "ignore", "pipe"] },
  );

  const exited = new Promise<void>((resolve) => {
    child.once("error", () => resolve());
    child.once("exit", () => resolve());
  });
  const stop = async () => {
    if (child.exitCode !== null || child.signalCode !== null) return;
    child.kill("SIGTERM");
    const timer = setTimeout(() => child.kill("SIGKILL"), 3000);
    try {
      await exited;
    } finally {
      clearTimeout(timer);
    }
  };

  try {
    const endpoint = await new Promise<string>((resolve, reject) => {
      let output = "";
      const timer = setTimeout(
        () =>
          reject(new Error("Timed out waiting for Chrome debugging endpoint")),
        30000,
      );
      const finish = (error?: Error, value?: string) => {
        clearTimeout(timer);
        child.stderr.removeListener("data", onData);
        child.removeListener("error", onError);
        child.removeListener("exit", onExit);
        if (error) reject(error);
        else resolve(value!);
      };
      const onData = (data: Buffer) => {
        output = (output + data.toString()).slice(-16384);
        const match = output.match(
          /DevTools listening on (ws:\/\/127\.0\.0\.1:\d+\/devtools\/browser\/[^\s]+)/,
        );
        if (match) finish(undefined, match[1]);
      };
      const onError = (error: Error) => finish(error);
      const onExit = () =>
        finish(
          new Error(
            `Chrome exited before its debugging endpoint was ready: ${output}`,
          ),
        );
      child.stderr.on("data", onData);
      child.once("error", onError);
      child.once("exit", onExit);
    });
    // Keep draining stderr so Chrome cannot block on a full pipe.
    child.stderr.resume();
    return { endpoint, stop };
  } catch (error) {
    await stop();
    throw error;
  }
};

/** Launch an isolated visible browser window without requesting focus. */
export async function launchBackgroundBrowser(
  chromium: Pick<BrowserType, "connectOverCDP">,
  profile: string,
  executable: string,
  start: StartChrome = startBackgroundChrome,
): Promise<{ context: BrowserContext; close(): Promise<void> }> {
  const process = await start(executable, profile);
  let browser: Browser | undefined;
  try {
    browser = await chromium.connectOverCDP(process.endpoint);
    const context = browser.contexts()[0];
    if (!context)
      throw new Error("Chrome did not provide a default browser context");
    const session = await browser.newBrowserCDPSession();
    await Promise.all([
      context.waitForEvent("page", { timeout: 30000 }),
      session.send("Target.createTarget", {
        url: "about:blank",
        newWindow: true,
        background: true,
      }),
    ]);
    await session.detach();
    const connectedBrowser = browser;
    return {
      context,
      close: async () => {
        try {
          await connectedBrowser.close();
        } finally {
          await process.stop();
        }
      },
    };
  } catch (error) {
    try {
      await browser?.close();
    } finally {
      await process.stop();
    }
    throw error;
  }
}
