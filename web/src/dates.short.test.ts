import { describe, expect, it } from "vitest";
import { shortLaycan } from "./dates";

describe("shortLaycan", () => {
  it("keeps a single laycan as it is", () => {
    expect(shortLaycan("10-15 JAN")).toBe("10-15 JAN");
    expect(shortLaycan(null)).toBeNull();
  });
  it("shows the first of several alternatives and how many more", () => {
    expect(shortLaycan("15 JAN ONWARDS OR 25 JAN ONW OR 10 FEB ONWARDS")).toBe("15 JAN ONWARDS +2 more");
    expect(shortLaycan("1-5 FEB or 10-15 FEB")).toBe("1-5 FEB +1 more");
  });
  it("doesn't split words that contain OR", () => {
    expect(shortLaycan("END OCTOBER")).toBe("END OCTOBER");
  });
});
