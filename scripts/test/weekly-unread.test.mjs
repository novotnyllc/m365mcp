import test from "node:test";
import { compare } from "./weekly-unread.mjs";

test("workerd weekly unread program costs fewer tokens at equal full and partial coverage", async () => {
  await compare();
});
