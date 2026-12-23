// Child-process entry point for the R04 fuzz harness.
//
// Usage: node fuzz-runner.mjs <base64-encoded input>
//
// Spawned by tests/robustness-fuzz.test.mjs; see tests/README.md for how the
// harness works and how to run it.
//
// The parser is expected to either return normally or raise a controlled
// parse error for malformed input. Both outcomes count as "survived" and exit
// with status 0. A process-level crash (uncaught fatal error, signal) or a hang
// is what the parent records, so that the harness stays focused on robustness
// rather than on the parser's documented error contract.
import { parseTnef } from "./parser-loader.mjs";

const base64 = process.argv[2] ?? "";
const input = Uint8Array.from(Buffer.from(base64, "base64"));

try {
  await parseTnef(input);
} catch {
  // Controlled parse errors are an accepted outcome for hostile input.
}

process.exit(0);
