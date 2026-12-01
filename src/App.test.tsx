import "@testing-library/jest-dom/vitest";
import { cleanup, render, screen } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import App from "./App";

const STORAGE_KEY = "outpost:sample-workspace:v1";

beforeEach(() => localStorage.removeItem(STORAGE_KEY));
afterEach(() => {
  cleanup();
  localStorage.removeItem(STORAGE_KEY);
});

describe("Outpost planning flow", () => {
  it("creates an outing and opens attendance planning", async () => {
    const user = userEvent.setup();
    render(<App />);

    await user.click(screen.getByRole("button", { name: "New outing" }));
    await user.type(
      screen.getByPlaceholderText("e.g. Spring campout"),
      "River weekend",
    );
    await user.type(
      screen.getByPlaceholderText("Campground or meeting place"),
      "Sample landing",
    );
    await user.click(screen.getByRole("button", { name: "Create outing" }));

    expect(
      screen.getByRole("heading", { name: "People & attendance" }),
    ).toBeVisible();
    expect(
      (screen.getByLabelText("Select outing") as HTMLSelectElement).value,
    ).toMatch(/^[0-9a-f-]{36}$/);
    expect(screen.getByText("0 selected")).toBeVisible();
    const saved = JSON.parse(localStorage.getItem(STORAGE_KEY) ?? "{}");
    const created = saved.outings.find(
      (outing: { name: string }) => outing.name === "River weekend",
    );
    expect(created.dutyRoles.length).toBeGreaterThan(0);
    expect(created.equipment.length).toBeGreaterThan(0);
  });
});
