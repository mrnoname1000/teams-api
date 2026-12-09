import { describe, expect, it, vi } from "vitest";
import { runInNewContext } from "node:vm";
import {
  createLoginNotification,
  createPromptDebouncer,
  detectLoginPrompt,
} from "../../src/auth/login-notification.js";

describe("login prompt detection", () => {
  it("detects a visible password field on the Microsoft sign-in page", async () => {
    const element = { getClientRects: () => [1], disabled: false };
    const page = {
      url: () => "https://login.microsoftonline.com/example",
      evaluate: async (script: string) =>
        runInNewContext(script, {
          document: {
            querySelectorAll: (selector: string) =>
              selector === 'input[type="password"]' ? [element] : [],
          },
          getComputedStyle: () => ({ visibility: "visible" }),
        }),
    };
    expect(await detectLoginPrompt(page as never)).toBe("password");
  });

  it("does not inspect pages outside the Microsoft login hosts", async () => {
    const page = {
      url: () => "https://login.microsoftonline.com.example.org/",
      evaluate: vi.fn(),
    };
    expect(await detectLoginPrompt(page as never)).toBeNull();
    expect(page.evaluate).not.toHaveBeenCalled();
  });
});

describe("login prompt debounce", () => {
  it("requires a sustained specific prompt, not just a long wait", () => {
    const check = createPromptDebouncer(6000);
    expect(check(null, 0)).toBe(false);
    expect(check(null, 30000)).toBe(false);
    expect(check("password", 30000)).toBe(false);
    expect(check("password", 36000)).toBe(true);
    expect(check("password", 39000)).toBe(false);
    expect(check(null, 42000)).toBe(false);
    expect(check("password", 45000)).toBe(false);
  });
});

describe("login notification lifecycle", () => {
  it("closes the temporary tab if notification permission fails", async () => {
    const dummy = { close: vi.fn(), isClosed: () => false };
    const session = { send: vi.fn(), detach: vi.fn() };
    const context = {
      browser: () => ({
        newBrowserCDPSession: vi.fn().mockResolvedValue(session),
      }),
      waitForEvent: vi.fn().mockResolvedValue(dummy),
      grantPermissions: vi.fn().mockRejectedValue(new Error("denied")),
    };
    const server = { origin: "http://127.0.0.1:1234", close: vi.fn() };
    await expect(
      createLoginNotification(
        context as never,
        {} as never,
        async () => server,
      ),
    ).rejects.toThrow("denied");
    expect(dummy.close).toHaveBeenCalledTimes(1);
    expect(server.close).toHaveBeenCalledTimes(1);
  });

  it("closes its temporary tab when login completes without a click", async () => {
    const dummy = {
      goto: vi.fn(),
      exposeFunction: vi.fn(),
      evaluate: vi.fn(),
      close: vi.fn(),
      isClosed: () => false,
    };
    const session = { send: vi.fn(), detach: vi.fn() };
    const context = {
      browser: () => ({
        newBrowserCDPSession: vi.fn().mockResolvedValue(session),
      }),
      waitForEvent: vi.fn().mockResolvedValue(dummy),
      grantPermissions: vi.fn(),
    };
    const server = { origin: "http://127.0.0.1:1234", close: vi.fn() };
    const notification = await createLoginNotification(
      context as never,
      {} as never,
      async () => server,
    );
    await notification.close();
    expect(dummy.close).toHaveBeenCalledTimes(1);
    expect(server.close).toHaveBeenCalledTimes(1);
  });

  it("creates a background tab and closes it after clicking before focusing login", async () => {
    let click: (() => Promise<void>) | undefined;
    const dummy = {
      goto: vi.fn(),
      exposeFunction: vi.fn(async (_name, callback) => {
        click = callback;
      }),
      evaluate: vi.fn(),
      close: vi.fn(),
      isClosed: () => false,
    };
    const login = { bringToFront: vi.fn(), isClosed: () => false };
    const session = { send: vi.fn(), detach: vi.fn() };
    const context = {
      browser: () => ({
        newBrowserCDPSession: vi.fn().mockResolvedValue(session),
      }),
      waitForEvent: vi.fn().mockResolvedValue(dummy),
      grantPermissions: vi.fn(),
    };
    const server = { origin: "http://127.0.0.1:1234", close: vi.fn() };
    const notification = await createLoginNotification(
      context as never,
      login as never,
      async () => server,
    );
    expect(session.send).toHaveBeenCalledWith("Target.createTarget", {
      url: "about:blank",
      background: true,
    });
    expect(login.bringToFront).not.toHaveBeenCalled();
    await click!();
    expect(dummy.close).toHaveBeenCalledTimes(1);
    expect(login.bringToFront).toHaveBeenCalledTimes(1);
    await notification.close();
    expect(dummy.close).toHaveBeenCalledTimes(1);
    expect(server.close).toHaveBeenCalledTimes(1);
  });
});
