if (process.argv.length !== 2) throw new Error("Usage: node scripts/research-preview.mjs");
process.argv.push("--research");
await import("./demo.mjs");
