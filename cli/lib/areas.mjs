export const AREAS = ["mail", "calendar", "files", "contacts", "tasks", "docs", "sheets", "slides", "chat"];

export function parseAreas(value) {
  if (value === "all") return [...AREAS];
  const parts = value.split(",").map(part => part.trim().toLowerCase());
  if (!parts.length || parts.some(part => !AREAS.includes(part)) || new Set(parts).size !== parts.length) {
    throw new Error(`Choose a comma-separated list from ${AREAS.join(", ")}, or all`);
  }
  return parts;
}
