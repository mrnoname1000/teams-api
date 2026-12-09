import { describe, expect, it, vi } from "vitest";
import { launchBackgroundBrowser } from "../../src/background-browser.js";

describe("launchBackgroundBrowser", () => {
  it("creates a visible window without activating it and cleans up its process", async () => {
    const page = {};
    const context = { waitForEvent: vi.fn().mockResolvedValue(page) };
    const session = {
      send: vi.fn().mockResolvedValue({ targetId: "page" }),
      detach: vi.fn(),
    };
    const browser = {
      contexts: () => [context],
      newBrowserCDPSession: vi.fn().mockResolvedValue(session),
      close: vi.fn(),
    };
    const chromium = { connectOverCDP: vi.fn().mockResolvedValue(browser) };
    const stop = vi.fn();
    const start = vi.fn().mockResolvedValue({
      endpoint: "ws://127.0.0.1:1234/devtools/browser/test",
      stop,
    });

    const result = await launchBackgroundBrowser(
      chromium as never,
      "/profile",
      "/chrome",
      start,
    );
    expect(start).toHaveBeenCalledWith("/chrome", "/profile");
    expect(session.send).toHaveBeenCalledWith("Target.createTarget", {
      url: "about:blank",
      newWindow: true,
      background: true,
    });
    expect(result.context).toBe(context);
    await result.close();
    expect(browser.close).toHaveBeenCalled();
    expect(stop).toHaveBeenCalled();
  });

  it("disconnects and stops Chrome if window creation fails", async () => {
    const context = { waitForEvent: vi.fn().mockResolvedValue({}) };
    const session = {
      send: vi.fn().mockRejectedValue(new Error("window failed")),
    };
    const browser = {
      contexts: () => [context],
      newBrowserCDPSession: vi.fn().mockResolvedValue(session),
      close: vi.fn(),
    };
    const chromium = { connectOverCDP: vi.fn().mockResolvedValue(browser) };
    const stop = vi.fn();
    const start = vi
      .fn()
      .mockResolvedValue({ endpoint: "ws://127.0.0.1:1234/test", stop });
    await expect(
      launchBackgroundBrowser(chromium as never, "/profile", "/chrome", start),
    ).rejects.toThrow("window failed");
    expect(browser.close).toHaveBeenCalled();
    expect(stop).toHaveBeenCalled();
  });

  it("stops the launched process if connection fails", async () => {
    const stop = vi.fn();
    const start = vi
      .fn()
      .mockResolvedValue({ endpoint: "ws://127.0.0.1:1234/test", stop });
    const chromium = {
      connectOverCDP: vi.fn().mockRejectedValue(new Error("connection failed")),
    };
    await expect(
      launchBackgroundBrowser(chromium as never, "/profile", "/chrome", start),
    ).rejects.toThrow("connection failed");
    expect(stop).toHaveBeenCalled();
  });
});
