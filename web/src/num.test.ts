import { describe, expect, it } from "vitest";
import { fmtK } from "./num";

describe("fmtK", () => {
  it("rounds to a sensible number of places", () => {
    expect(fmtK(3.210113)).toBe("3.21");
    expect(fmtK(5.25)).toBe("5.25");
    expect(fmtK(46.5)).toBe("46.5");
    expect(fmtK(63.512)).toBe("63.5");
    expect(fmtK(50)).toBe("50");
    expect(fmtK(154.5)).toBe("155");
  });
});
