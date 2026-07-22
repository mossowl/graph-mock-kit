import { describe, expect, it } from "vitest";
import { GraphError, graphErrors } from "../src/index.js";

describe("GraphError helpers", () => {
  it("builds stable Graph-shaped payloads for common statuses", () => {
    const cases = [
      graphErrors.badRequest("invalid filter"),
      graphErrors.unauthorized(),
      graphErrors.forbidden(),
      graphErrors.notFound("users/missing"),
      graphErrors.conflict("etag mismatch"),
      graphErrors.throttled(3),
      graphErrors.serviceUnavailable(),
    ] as const;

    const statuses = cases.map((e) => e.status);
    expect(statuses).toEqual([400, 401, 403, 404, 409, 429, 503]);

    for (const err of cases) {
      expect(err).toBeInstanceOf(GraphError);
      expect(err).toBeInstanceOf(Error);
      const json = err.toJSON();
      expect(json.error.code).toBe(err.code);
      expect(json.error.message).toBe(err.message);
      expect(json.error.innerError["request-id"]).toBe(err.requestId);
    }
  });
});
