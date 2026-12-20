import type { Right } from "@m365mcp/broker/src/oauth.ts";
import { rights } from "@m365mcp/graph/src/catalog.ts";
import { programRight } from "../src/program-policy.ts";

// Synthetic UI coverage only. Nothing here contributes to the deployed catalog.
function example(id: string, label: string, effect: string, section = ""): Right & {
  picker?: { section: string; preset: string };
} {
  return {
    id, label, effect, revision: "test", scopes: ["Fixture.Permission"],
    description: "Example for the access picker.",
    ...((effect === "read" || effect === "write") && { picker: { section, preset: effect } }),
  };
}

export const sampleRights = [
  ...rights, programRight,
  example("calendar.read", "Read events", "read"),
  example("people.read", "Read contacts", "read"),
  example("tasks.todo.read", "Read To Do lists", "read", "To Do"),
  example("tasks.todo.write", "Edit To Do lists", "write", "To Do"),
  example("tasks.planner.read", "Read plans", "read", "Planner"),
  example("tasks.planner.write", "Edit plans", "write", "Planner"),
  example("teams.read", "Read chats", "read"),
  example("teams.post", "Post a message", "post"),
  example("meetings.read", "Read meeting details", "read"),
  example("files.read", "Read files", "read"),
  example("excel.read", "Read workbooks", "read"),
  example("sharepoint.read", "Read sites", "read"),
  example("onenote.read", "Read notebooks", "read"),
];
