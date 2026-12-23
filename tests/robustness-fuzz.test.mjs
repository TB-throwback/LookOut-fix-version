import test from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import {
  attachmentAttributes,
  buildTnef,
  MAPI_PROP,
  mapiPropsAttribute,
  mapiStringProperty,
  messageClassAttribute,
} from "./helpers/tnef-builder.mjs";

// R04 is an opt-in harness. Normal CI runs the test as skipped; enable it with
// LOOKOUT_FUZZ=1 (optionally LOOKOUT_FUZZ_SEED / LOOKOUT_FUZZ_ITERATIONS) to
// fuzz the parser in child processes that are killed at a fixed deadline.
const RUN = process.env.LOOKOUT_FUZZ === "1";
const SEED = Number(process.env.LOOKOUT_FUZZ_SEED ?? 0x5eed) >>> 0;
const ITERATIONS = Number(process.env.LOOKOUT_FUZZ_ITERATIONS ?? 32);
const DEADLINE_MS = Number(process.env.LOOKOUT_FUZZ_DEADLINE_MS ?? 5000);

function makeRng(seed) {
  let state = seed >>> 0;
  return () => {
    state = (state * 1664525 + 1013904223) >>> 0;
    return state / 0x100000000;
  };
}

function fixtures() {
  return [
    buildTnef(
      attachmentAttributes({
        filename: "fixture.bin",
        data: Array.from({ length: 64 }, (_, index) => index),
      }),
    ),
    buildTnef([
      messageClassAttribute("IPM.Appointment"),
      mapiPropsAttribute([
        mapiStringProperty(MAPI_PROP.CONVERSATION_TOPIC, "Project sync"),
      ]),
    ]),
  ];
}

function mutate(input, rng) {
  const bytes = Uint8Array.from(input);
  const mutations = 1 + Math.floor(rng() * 8);
  for (let i = 0; i < mutations; i++) {
    if (bytes.length === 0) {
      break;
    }
    const choice = rng();
    const position = Math.floor(rng() * bytes.length);
    if (choice < 0.6) {
      bytes[position] = Math.floor(rng() * 256);
    } else if (choice < 0.8) {
      bytes[position] ^= 1 << Math.floor(rng() * 8);
    } else {
      return bytes.slice(0, position);
    }
  }
  return bytes;
}

function runHarness() {
  const runner = fileURLToPath(
    new URL("./helpers/fuzz-runner.mjs", import.meta.url),
  );
  const rng = makeRng(SEED);
  const corpus = fixtures();
  const outcomes = [];

  for (let i = 0; i < ITERATIONS; i++) {
    const mutated = mutate(corpus[i % corpus.length], rng);
    const result = spawnSync(
      process.execPath,
      [runner, Buffer.from(mutated).toString("base64")],
      { timeout: DEADLINE_MS, encoding: "utf8" },
    );

    if (result.error && result.error.code === "ETIMEDOUT") {
      outcomes.push("timeout");
    } else if (result.signal) {
      outcomes.push("signal:" + result.signal);
    } else if (result.status !== 0) {
      outcomes.push("exit:" + result.status);
    } else {
      outcomes.push("ok");
    }
  }

  return outcomes;
}

test(
  "R04 seeded mutation harness survives every input deterministically",
  { skip: RUN ? false : "set LOOKOUT_FUZZ=1 to run the fuzz harness" },
  () => {
    const first = runHarness();
    const second = runHarness();

    assert.deepEqual(
      second,
      first,
      "outcomes must be reproducible for a fixed seed",
    );
    assert.deepEqual(
      first.filter((outcome) => outcome !== "ok"),
      [],
      "no mutation should crash or hang the parser",
    );
  },
);
