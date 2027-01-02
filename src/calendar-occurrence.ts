// A slot is a date or an absolute instant. Never guess an offset for a local time.
export function originalSlot(value: unknown): string | null {
  if (typeof value !== "string") return null;
  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) {
    const ms = Date.parse(`${value}T00:00:00Z`);
    return Number.isFinite(ms) && new Date(ms).toISOString().slice(0, 10) === value ? value : null;
  }
  const parts = /^(\d{4}-\d{2}-\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.(\d{1,7}))?(Z|[+-](\d{2}):(\d{2}))$/i.exec(value);
  if (!parts || !originalSlot(parts[1]) || Number(parts[2]) > 23 || Number(parts[3]) > 59 || Number(parts[4]) > 59 || Number(parts[7] ?? 0) > 23 || Number(parts[8] ?? 0) > 59) return null;
  const ms = Date.parse(value);
  if (!Number.isFinite(ms)) return null;
  const extra = (parts[5] ?? "").slice(3).replace(/0+$/, "");
  return new Date(ms).toISOString().replace(/Z$/, `${extra}Z`);
}
