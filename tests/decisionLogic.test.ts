import { describe, expect, it } from "vitest";
import {
  NONE_OPTION_KEY,
  buildDealFolderChoiceCriteria,
  interpretDealFolderChoiceAnswer,
  isDecisionModelNotFoundError,
  type DealFolderCandidate,
} from "../electron/decisionLogic";

function makeFolders(): DealFolderCandidate[] {
  return [
    { id: "f-closed", propertyAddress: "100 Old Mill Rd", clientNames: "Smith", status: "closed" },
    {
      id: "f-active-1",
      propertyAddress: "742 Evergreen Terrace",
      clientNames: "John & Jane Doe",
      status: "active",
    },
    {
      id: "f-active-2",
      propertyAddress: "88 Oak Ave",
      clientNames: "Lee",
      status: "pending_review",
    },
  ];
}

describe("decisionLogic (Broker PDF Desktop)", () => {
  it("prioritizes open/active Deal Folders first and appends __none__", () => {
    const built = buildDealFolderChoiceCriteria(makeFolders());
    expect(built).not.toBeNull();
    if (!built) return;

    expect(Object.keys(built.criteria)).toEqual([
      "folder_0",
      "folder_1",
      "folder_2",
      NONE_OPTION_KEY,
    ]);
    expect(built.keyToFolder.get("folder_0")?.id).toBe("f-active-1");
    expect(built.keyToFolder.get("folder_1")?.id).toBe("f-active-2");
    expect(built.keyToFolder.get("folder_2")?.id).toBe("f-closed");
    expect(built.criteria.folder_0).toContain("742 Evergreen Terrace");
    expect(built.criteria.folder_0).toContain("John & Jane Doe");
  });

  it("matches only at confidence >= 0.75 and rejects __none__", () => {
    const built = buildDealFolderChoiceCriteria(makeFolders())!;
    expect(
      interpretDealFolderChoiceAnswer(
        { type: "choice", choice: "folder_0", confidence: 0.92, probabilities: {} },
        built.keyToFolder
      )
    ).toEqual({
      matched: true,
      folderId: "f-active-1",
      propertyAddress: "742 Evergreen Terrace",
      confidence: 0.92,
    });

    expect(
      interpretDealFolderChoiceAnswer(
        { type: "choice", choice: "folder_0", confidence: 0.61, probabilities: {} },
        built.keyToFolder
      ).matched
    ).toBe(false);

    expect(
      interpretDealFolderChoiceAnswer(
        { type: "choice", choice: NONE_OPTION_KEY, confidence: 0.97, probabilities: {} },
        built.keyToFolder
      ).matched
    ).toBe(false);
  });

  it("detects 404 model-not-found errors without misclassifying auth failures", () => {
    expect(isDecisionModelNotFoundError({ status: 404 })).toBe(true);
    expect(isDecisionModelNotFoundError(new Error("404 NOT_FOUND"))).toBe(true);
    expect(isDecisionModelNotFoundError(new Error("401 Unauthorized"))).toBe(false);
  });
});
