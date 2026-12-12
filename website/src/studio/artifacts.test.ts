import type { StudioArtifactDescriptor } from "pptx-ui/studio-protocol";
import { describe, expect, it, vi } from "vitest";
import type { StudioClient } from "./client";
import { artifactFilename, downloadStudioArtifact, safeArtifactBaseName, validateArtifactBlob } from "./artifacts";

const descriptor: StudioArtifactDescriptor = {
  kind: "pptx",
  url: "/api/studio/runs/run-1/artifacts/pptx",
  mediaType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  bytes: 4,
};

function client(blob: Blob): StudioClient {
  return {
    artifact: vi.fn(async () => blob),
    compile: vi.fn(),
    health: vi.fn(),
    importOwnedPptx: vi.fn(),
  } as unknown as StudioClient;
}

describe("Studio artifact downloads", () => {
  it("uses safe deterministic filenames for every fixed artifact kind", () => {
    expect(safeArtifactBaseName(" Q3 Board / Update.pptx ")).toBe("Q3-Board-Update-pptx");
    expect(artifactFilename("pptx", "Board update")).toBe("Board-update.pptx");
    expect(artifactFilename("deckspec", "Board update")).toBe("Board-update.pptx-ui.json");
    expect(artifactFilename("html", "Board update")).toBe("Board-update-preview.html");
  });

  it("checks real artifact signatures and rejects malformed content", async () => {
    await expect(
      validateArtifactBlob("pptx", new Blob([new Uint8Array([0x50, 0x4b, 0x03, 0x04])])),
    ).resolves.toBeUndefined();
    await expect(validateArtifactBlob("pptx", new Blob(["no"]))).rejects.toThrow(/ZIP package/u);
    await expect(
      validateArtifactBlob("html", new Blob(["<!doctype html><title>Preview</title>"])),
    ).resolves.toBeUndefined();
    await expect(validateArtifactBlob("manifest", new Blob(['{"ok":true}']))).resolves.toBeUndefined();
    await expect(validateArtifactBlob("diagnostics", new Blob(["not json"]))).rejects.toThrow(/valid JSON/u);
  });

  it("downloads authenticated bytes, clicks a safe anchor, and revokes its object URL", async () => {
    const click = vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(() => undefined);
    const url = { createObjectURL: vi.fn(() => "blob:artifact"), revokeObjectURL: vi.fn() };
    const filename = await downloadStudioArtifact({
      client: client(new Blob([new Uint8Array([0x50, 0x4b, 0x03, 0x04])])),
      descriptor,
      baseName: "Board update",
      document,
      url,
    });

    expect(filename).toBe("Board-update.pptx");
    expect(click).toHaveBeenCalledOnce();
    expect(url.createObjectURL).toHaveBeenCalledOnce();
    await vi.waitFor(() => expect(url.revokeObjectURL).toHaveBeenCalledWith("blob:artifact"));
  });
});
