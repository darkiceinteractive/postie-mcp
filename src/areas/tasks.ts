import { TASK_SCOPES, TASK_TOOLS } from "../tasks-tools";
import type { Area } from "../areas";

export const tasks: Area = {
  id: "tasks",
  label: "Tasks",
  description: "List, add, change and complete tasks and task lists. Needed for the Tasks switches.",
  scopes: { google: [TASK_SCOPES.google.write], microsoft: [TASK_SCOPES.microsoft.write], zoho: [TASK_SCOPES.zoho.read] },
  services: {
    tasks_changes: { label: "Zoho task changes", description: "Create and change personal tasks", scopes: { google: [], microsoft: [], zoho: [TASK_SCOPES.zoho.create, TASK_SCOPES.zoho.update] } },
    tasks_removal: { label: "Zoho task deletion", description: "Delete personal tasks", scopes: { google: [], microsoft: [], zoho: [TASK_SCOPES.zoho.delete] } },
  },
  groups: [
    { id: "tasks", label: "Tasks", description: "Read task lists and tasks", defaultOn: true },
    { id: "tasks_edit", label: "Task changes", description: "Create and change tasks and lists", defaultOn: true },
    { id: "tasks_delete", label: "Delete tasks", description: "Delete tasks and lists", defaultOn: false },
  ],
  tools: TASK_TOOLS,
};
