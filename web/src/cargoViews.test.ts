import { describe, expect, it } from "vitest";
import { cargoViews } from "./CargoTable";
import type { StoredEmail } from "./store";

const order = (account: string | null) => ({
  kind: "voyage", account, cargo: "AGRO", qty_min_k: 25, qty_max_k: 25, tolerance: "10%", load_location: "CONSTANTZA", load_country: "RO",
  discharge_location: "MARMARA", discharge_country: "TR", laycan: "1-15 FEB", vessel: null, duration: null, rates: null, commission: null, notes: null,
});
const email = (id: string, received: string, account: string | null) =>
  ({ id, received, from: `${id}@demo.test`, subject: "Cargo", webLink: "#", vessels: [], cargoes: [order(account)] }) as unknown as StoredEmail;

describe("cargoViews", () => {
  it("keeps the account from an earlier email of the same order when the newest leaves it out", () => {
    const [row] = cargoViews([email("a", "2026-12-20T10:00:00Z", "AGROTRADE"), email("b", "2026-12-21T10:00:00Z", null)], { zonesReady: false, rowZones: {} });
    expect(row.from).toBe("b@demo.test");
    expect(row.account).toBe("AGROTRADE");
  });
  it("prefers the newest email's own account", () => {
    const [row] = cargoViews([email("a", "2026-12-20T10:00:00Z", "OLD"), email("b", "2026-12-21T10:00:00Z", "NEW")], { zonesReady: false, rowZones: {} });
    expect(row.account).toBe("NEW");
  });
});
