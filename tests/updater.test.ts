import { describe, expect, it, vi } from "vitest";
import {
  checkGithubLatestRelease,
  compareSemver,
  parseSha512FromMacManifest,
  pickMacManifestUrl,
  pickPlatformMacZipUrl,
  pickPlatformReleaseAssetUrl,
  pickReleaseDownloadUrl,
  resolveAppBundlePath,
  selectLatestReleaseForPlatform,
} from "../electron/updaterLogic";

describe("updaterLogic", () => {
  it("compares semver strings with optional v prefix", () => {
    expect(compareSemver("1.0.1", "1.0.0")).toBeGreaterThan(0);
    expect(compareSemver("v1.2.0", "1.1.9")).toBeGreaterThan(0);
    expect(compareSemver("v1.0.0", "1.0.0")).toBe(0);
    expect(compareSemver("1.0.0", "1.1.0")).toBeLessThan(0);
  });

  it("picks strictly the right platform installer asset or returns null when missing", () => {
    const assets = [
      { name: "Broker-PDF-Setup-1.1.0.exe.blockmap", browser_download_url: "https://ex/blockmap" },
      { name: "Broker-PDF-Setup-1.1.0.exe", browser_download_url: "https://ex/win.exe" },
      { name: "Broker-PDF-1.1.0-arm64.dmg", browser_download_url: "https://ex/mac.dmg" },
    ];
    expect(pickReleaseDownloadUrl(assets, "win32", "https://ex/rel")).toBe("https://ex/win.exe");
    expect(pickReleaseDownloadUrl(assets, "darwin", "https://ex/rel")).toBe("https://ex/mac.dmg");
    expect(pickReleaseDownloadUrl([], "darwin", "https://ex/rel")).toBe("https://ex/rel");
    expect(
      pickPlatformReleaseAssetUrl(
        [{ name: "Broker-PDF-Setup-1.1.0.exe", browser_download_url: "https://ex/win.exe" }],
        "darwin"
      )
    ).toBeNull();
    expect(
      pickPlatformReleaseAssetUrl(
        [{ name: "Broker-PDF-1.0.1-arm64.dmg", browser_download_url: "https://ex/mac.dmg" }],
        "win32"
      )
    ).toBeNull();
  });

  it("never advertises a Windows-only release to macOS and picks newest Mac DMG instead", async () => {
    const mockFetch = vi.fn(async () => {
      return new Response(
        JSON.stringify([
          {
            tag_name: "v1.1.0",
            html_url: "https://github.com/billegan235/broker-pdf/releases/tag/v1.1.0",
            assets: [
              {
                name: "Broker-PDF-Setup-1.1.0.exe",
                browser_download_url:
                  "https://github.com/billegan235/broker-pdf/releases/download/v1.1.0/Broker-PDF-Setup-1.1.0.exe",
              },
            ],
          },
          {
            tag_name: "v1.0.1",
            html_url: "https://github.com/billegan235/broker-pdf/releases/tag/v1.0.1",
            assets: [
              {
                name: "Broker-PDF-1.0.1-arm64.dmg",
                browser_download_url:
                  "https://github.com/billegan235/broker-pdf/releases/download/v1.0.1/Broker-PDF-1.0.1-arm64.dmg",
              },
            ],
          },
        ]),
        { status: 200 }
      );
    });

    const macFrom100 = await checkGithubLatestRelease(
      "billegan235",
      "broker-pdf",
      "1.0.0",
      "darwin",
      mockFetch as unknown as typeof fetch
    );
    expect(macFrom100.updateAvailable).toBe(true);
    expect(macFrom100.latestVersion).toBe("1.0.1");
    expect(macFrom100.downloadUrl).toContain("Broker-PDF-1.0.1-arm64.dmg");
    expect(macFrom100.downloadUrl).not.toContain(".exe");

    const macFrom101 = await checkGithubLatestRelease(
      "billegan235",
      "broker-pdf",
      "1.0.1",
      "darwin",
      mockFetch as unknown as typeof fetch
    );
    expect(macFrom101.updateAvailable).toBe(false);
    expect(macFrom101.missingPlatformAsset).toBe(true);

    const winRes = await checkGithubLatestRelease(
      "billegan235",
      "broker-pdf",
      "1.0.1",
      "win32",
      mockFetch as unknown as typeof fetch
    );
    expect(winRes.updateAvailable).toBe(true);
    expect(winRes.latestVersion).toBe("1.1.0");
    expect(winRes.downloadUrl).toContain("Broker-PDF-Setup-1.1.0.exe");
  });

  it("ignores draft and prerelease entries", () => {
    const res = selectLatestReleaseForPlatform(
      [
        {
          tag_name: "v9.9.9",
          draft: true,
          assets: [{ name: "Broker-PDF-9.9.9-arm64.dmg", browser_download_url: "https://ex/draft.dmg" }],
        },
        {
          tag_name: "v1.1.1",
          assets: [{ name: "Broker-PDF-1.1.1-arm64.dmg", browser_download_url: "https://ex/1.1.1.dmg" }],
        },
      ],
      "1.1.0",
      "darwin",
      "https://github.com/billegan235/broker-pdf/releases"
    );
    expect(res.updateAvailable).toBe(true);
    expect(res.latestVersion).toBe("1.1.1");
    expect(res.downloadUrl).toBe("https://ex/1.1.1.dmg");
  });

  it("extracts macOS zip/manifest URLs, parses SHA-512, and validates writable bundle paths", () => {
    const assets = [
      { name: "Broker-PDF-1.1.3-arm64.dmg", browser_download_url: "https://ex/Broker-PDF-1.1.3-arm64.dmg" },
      { name: "Broker-PDF-1.1.3-arm64-mac.zip", browser_download_url: "https://ex/Broker-PDF-1.1.3-arm64-mac.zip" },
      { name: "latest-mac.yml", browser_download_url: "https://ex/latest-mac.yml" },
    ];
    expect(pickPlatformMacZipUrl(assets)).toBe("https://ex/Broker-PDF-1.1.3-arm64-mac.zip");
    expect(pickMacManifestUrl(assets)).toBe("https://ex/latest-mac.yml");

    const yml = [
      "version: 1.1.3",
      "files:",
      "  - url: Broker-PDF-1.1.3-arm64-mac.zip",
      "    sha512: abc123zip==",
      "    size: 136000000",
      "  - url: Broker-PDF-1.1.3-arm64.dmg",
      "    sha512: xyz789dmg==",
      "    size: 141000000",
      "path: Broker-PDF-1.1.3-arm64-mac.zip",
      "sha512: abc123zip==",
    ].join("\n");
    expect(parseSha512FromMacManifest(yml, "Broker-PDF-1.1.3-arm64-mac.zip")).toBe("abc123zip==");
    expect(parseSha512FromMacManifest(yml, "Broker%20PDF-1.1.3-arm64.dmg")).toBe("xyz789dmg==");

    expect(resolveAppBundlePath("/Applications/Broker PDF.app/Contents/MacOS/Broker PDF")).toBe(
      "/Applications/Broker PDF.app"
    );
    expect(resolveAppBundlePath("/Volumes/Broker PDF/Broker PDF.app/Contents/MacOS/Broker PDF")).toBeNull();
    expect(
      resolveAppBundlePath("/private/var/folders/x/y/AppTranslocation/abc/d/Broker PDF.app/Contents/MacOS/Broker PDF")
    ).toBeNull();

    const relResult = selectLatestReleaseForPlatform(
      [{ tag_name: "v1.1.3", assets }],
      "1.1.2",
      "darwin",
      "https://github.com/billegan235/broker-pdf/releases"
    );
    expect(relResult.macZipUrl).toBe("https://ex/Broker-PDF-1.1.3-arm64-mac.zip");
    expect(relResult.macManifestUrl).toBe("https://ex/latest-mac.yml");
  });
});
